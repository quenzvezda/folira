using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using static Folira.ReadingPackage;

namespace Folira;

// Synthetic coverage for direct (OpenXML, no Office) Excel reading extensions: tolerant
// lookup, value search, structure inspection, shared formulas and threaded comments.
public static partial class ExcelDirectVerification
{
    const string ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    const string WorksheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

    static void Check(bool value, string label)
    {
        if (!value)
            throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static JsonElement Data(CallToolResult result)
    {
        using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true)
            throw new InvalidOperationException(json.RootElement.ToString());
        return json.RootElement.GetProperty("data").Clone();
    }

    static JsonElement Page(CallToolResult result) => Data(result).GetProperty("result");

    static JsonElement Items(CallToolResult result) => Page(result).GetProperty("items");

    static string? Next(JsonElement page) => page.GetProperty("pagination").Next();

    static string? ErrorField(CallToolResult result, string field)
    {
        using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        return result.IsError == true ? json.RootElement.GetProperty("error").GetProperty(field).GetString() : null;
    }
    static void Error(CallToolResult result, string code, string label)
    {
        using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        Check(result.IsError == true && json.RootElement.GetProperty("error").GetProperty("code").GetString() == code, label + " (" + code + ")");
    }

    static string Hash(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    static string Revision(string path) => "sha256:" + Hash(path).ToLowerInvariant();

    static string Text(string address, string value) => $"<c r='{address}' t='inlineStr'><is><t xml:space='preserve'>{System.Security.SecurityElement.Escape(value)}</t></is></c>";

    static string Number(string address, string value, int? style = null) => $"<c r='{address}'{(style is null ? "" : $" s='{style}'")}><v>{value}</v></c>";

    static string TextRow(int row, params string[] values) => $"<row r='{row}'>" + string.Concat(values.Select((v, i) => v.Length == 0 ? "" : Text(Column(i + 1) + row, v))) + "</row>";

    static string Sheet(string rows, string after = "") => $"<worksheet xmlns='{S}' xmlns:r='{R}'><sheetData>{rows}</sheetData>{after}</worksheet>";

    internal sealed record SheetPart(string Name, string Xml, string? Relationships = null, string State = "visible");

    // Builds a minimal transitional package. Extra parts are written verbatim; content types
    // cover every worksheet, so the stricter editing validation accepts these fixtures too.
    internal static void Package(string path, SheetPart[] sheets, string workbookInner = "", Dictionary<string, (string Xml, string? ContentType)>? parts = null, string workbookRelationships = "")
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        parts ??= [];
        string overrides = string.Concat(sheets.Select((_, i) => $"<Override PartName='/xl/worksheets/sheet{i + 1}.xml' ContentType='{WorksheetType}'/>")) +
            string.Concat(parts.Where(p => p.Value.ContentType is not null).Select(p => $"<Override PartName='/{p.Key}' ContentType='{p.Value.ContentType}'/>"));
        ReadingFixtures.Put(zip, "[Content_Types].xml", $"<Types xmlns='{ContentTypes}'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>{overrides}</Types>");
        ReadingFixtures.Put(zip, "_rels/.rels", $"<Relationships xmlns='{P}'><Relationship Id='rId1' Type='{R}/officeDocument' Target='xl/workbook.xml'/></Relationships>");
        string sheetEntries = string.Concat(sheets.Select((s, i) => $"<sheet name='{System.Security.SecurityElement.Escape(s.Name)}' sheetId='{i + 1}'{(s.State == "visible" ? "" : $" state='{s.State}'")} r:id='s{i + 1}'/>"));
        ReadingFixtures.Put(zip, "xl/workbook.xml", $"<workbook xmlns='{S}' xmlns:r='{R}'><sheets>{sheetEntries}</sheets>{workbookInner}</workbook>");
        ReadingFixtures.Put(zip, "xl/_rels/workbook.xml.rels", $"<Relationships xmlns='{P}'>" + string.Concat(sheets.Select((_, i) => $"<Relationship Id='s{i + 1}' Type='{R}/worksheet' Target='worksheets/sheet{i + 1}.xml'/>")) + workbookRelationships + "</Relationships>");
        for (int i = 0; i < sheets.Length; i++)
        {
            ReadingFixtures.Put(zip, $"xl/worksheets/sheet{i + 1}.xml", sheets[i].Xml);
            if (sheets[i].Relationships is string relationships)
                ReadingFixtures.Put(zip, $"xl/worksheets/_rels/sheet{i + 1}.xml.rels", $"<Relationships xmlns='{P}'>{relationships}</Relationships>");
        }
        foreach (var part in parts)
            ReadingFixtures.Put(zip, part.Key, part.Value.Xml);
    }

    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory))
            throw new ArgumentException("Use a fresh excel-direct-test evidence directory");
        Directory.CreateDirectory(directory);
        using var tools = new Tools(new FilePolicy([directory]));
        var evidence = new Dictionary<string, object>();
        evidence["lookup"] = LookupChecks(directory, tools);
        evidence["valueSearch"] = ValueSearchChecks(directory, tools);
        evidence["structures"] = StructureChecks(directory, tools);
        evidence["sharedFormulas"] = SharedFormulaChecks(directory, tools);
        evidence["threadedComments"] = ThreadedCommentChecks(directory, tools);
        evidence["images"] = ImageChecks(directory, tools);
        evidence["fills"] = FillChecks(directory, tools);
        evidence["changes"] = ChangeChecks(directory, tools);
        evidence["summary"] = SummaryChecks(directory, tools);
        await ProtocolChecks(directory);
        await File.WriteAllTextAsync(Path.Combine(directory, "excel-direct.json"), JsonSerializer.Serialize(new { status = "pass", scope = "synthetic direct OpenXML reading and editing-preparation checks; no Office activation", evidence }, Program.Json));
        Console.WriteLine("Excel direct-processing verification complete; synthetic fixtures only, Office not started.");
    }

    // Goal 1: opt-in tolerant lookup and AND filters; exact default unchanged.
    static object LookupChecks(string directory, Tools tools)
    {
        string path = Path.Combine(directory, "lookup.xlsx");
        Package(path,
        [
            new("Loose", Sheet(TextRow(1, "Key ", "status", "Owner", "Region") + TextRow(2, "CASE-001", "Ready", "Avery", "North") + TextRow(3, "case-001 ", "Pending", "Blake", "South") +
                TextRow(4, "CASE-0011", "Ready", "Casey", "North") + TextRow(5, "CASE-002", "Ready", "Avery", "North") + TextRow(6, " CASE-003 ", "Ready", "", "North"))),
            new("LooseAmbiguous", Sheet(TextRow(1, "Key", "Status", "status ") + TextRow(2, "CASE-001", "Ready", "Old")))
        ]);
        string before = Hash(path);
        JsonElement Find(string key, string[] columns, string headerMatch = "exact", string keyMatch = "exact", ColumnFilter[]? filters = null, string sheet = "Loose", int pageSize = 100, string? continuation = null)
            => Items(tools.FindRows(path, [sheet], "Key", key, columns, pageSize: pageSize, continuation: continuation, headerMatch: headerMatch, keyMatch: keyMatch, filters: filters).Result);
        int[] Rows(JsonElement items) => items.EnumerateArray().Where(i => i.TryGetProperty("row", out _)).Select(i => i.GetProperty("row").GetInt32()).ToArray();

        var exact = Find("CASE-001", ["status"]);
        Check(exact[0].GetProperty("status").GetString() == "header_not_found" && exact[0].GetProperty("likelyHeader").GetRawText() == "{\"row\":1,\"headers\":[\"Key\",\"status\",\"Owner\",\"Region\"]}" && exact[0].GetProperty("note").GetString()!.Contains("trimmedCaseInsensitive", StringComparison.Ordinal),
            "an exact lookup does not find a trailing-space header, and says which headers there are and how to match them");
        var trimmed = Find("CASE-001", ["Status", "Owner"], headerMatch: "trimmedCaseInsensitive");
        var summary = trimmed[0];
        Check(summary.GetProperty("status").GetString() == "unique_key" && Rows(trimmed).SequenceEqual([2]) &&
            summary.GetProperty("resolvedHeaders").EnumerateArray().Any(h => h.GetProperty("storedHeader").GetString() == "Key " && h.GetProperty("column").GetString() == "A") &&
            summary.GetProperty("matching").GetString()!.Contains("headers: ordinal ignore-case after removing leading/trailing Unicode whitespace"),
            "trimmedCaseInsensitive headers resolve stored 'Key '/'status' and report the stored header texts");
        Check(trimmed[1].GetProperty("values").EnumerateObject().First().Name == "Status" && trimmed[1].GetProperty("values").GetProperty("Status").GetString() == "Ready",
            "requested column names are echoed while values come from the resolved stored header");
        int Count(string key, string keyMatch, ColumnFilter[]? filters = null) => Find(key, ["Owner"], "trimmedCaseInsensitive", keyMatch, filters)[0].GetProperty("matchCount").GetInt32();
        Check(Count("CASE-001", "exact") == 1 && Count("CASE-001", "trimmed") == 1 && Count("CASE-001", "caseInsensitive") == 1 && Count("CASE-001", "trimmedCaseInsensitive") == 2,
            "key modes are distinct: only trimmedCaseInsensitive matches 'case-001 '");
        Check(Count("CASE-003", "trimmed") == 1, "trimmed key matching removes no-break spaces");
        Check(Count("CASE-00", "contains") == 4 && Count("case-00", "containsCaseInsensitive") == 5 && Count("case-00", "contains") == 1, "contains modes are ordinal substrings with explicit case behaviour");
        var duplicate = Find("case-001", ["Owner"], "trimmedCaseInsensitive", "trimmedCaseInsensitive");
        Check(duplicate[0].GetProperty("status").GetString() == "multiple_rows" && Rows(duplicate).SequenceEqual([2, 3]), "loose key duplicates are counted before rows are listed");
        ColumnFilter[] north = [new("Region", "North"), new("STATUS", "ready", "caseInsensitive")];
        var filtered = Find("case-00", ["Owner"], "trimmedCaseInsensitive", "containsCaseInsensitive", north);
        Check(filtered[0].GetProperty("matchCount").GetInt32() == 4 && Rows(filtered).SequenceEqual([2, 4, 5, 6]) && filtered[0].GetProperty("filters").GetArrayLength() == 2 &&
            filtered[0].GetProperty("matching").GetString()!.Contains("2 filter(s) combined with AND"), "filters combine with AND and are reported with their resolved columns");
        Check(Count("case-00", "containsCaseInsensitive", [.. north, new("Owner", "ave", "containsCaseInsensitive")]) == 2, "a third filter narrows the AND result");
        Check(Count("case-00", "containsCaseInsensitive", [new("Owner", "")]) == 0, "an empty-text filter does not match absent cells");
        var filterOnly = Find("CASE-001", ["Owner"], filters: [new("Region", "North")], sheet: "Loose");
        Check(filterOnly[0].GetProperty("status").GetString() == "header_not_found" && filterOnly[0].TryGetProperty("likelyHeader", out _),
            "exact headers with filters still refuse the trailing-space header and list the headers");
        Check(Find("CASE-001", ["Owner"], "trimmed", filters: [new("Missing", "x")])[0].GetProperty("status").GetString() == "header_not_found", "missing filter header is explicit");

        Check(Find("CASE-001", ["Status"], sheet: "LooseAmbiguous")[0].GetProperty("status").GetString() == "unique_key", "exact headers distinguish 'Status' and 'status '");
        Check(Find("CASE-001", ["Status"], "caseInsensitive", sheet: "LooseAmbiguous")[0].GetProperty("status").GetString() == "unique_key", "caseInsensitive headers keep trailing whitespace significant");
        var ambiguous = Find("CASE-001", ["Status"], "trimmedCaseInsensitive", sheet: "LooseAmbiguous")[0];
        var collision = ambiguous.GetProperty("duplicateHeaders")[0];
        Check(ambiguous.GetProperty("status").GetString() == "ambiguous_header" && collision.GetProperty("storedHeaders").EnumerateArray().Select(h => h.GetString()).SequenceEqual(["Status", "status "]) &&
            collision.GetProperty("columnIndices").EnumerateArray().Select(c => c.GetInt32()).SequenceEqual([2, 3]) && ambiguous.GetProperty("headerMatch").GetString() == "trimmedCaseInsensitive",
            "loose header collision is reported as ambiguous with every stored header; no column is chosen");

        Error(tools.FindRows(path, ["Loose"], "Key", "2026-01-01", ["Owner"], keyType: "date", keyMatch: "contains").Result, "invalid_input", "date keys refuse loose key matching");
        Error(tools.FindRows(path, ["Loose"], "Key", "CASE", ["Owner"], keyMatch: "fuzzy").Result, "invalid_input", "unknown key match mode refused");
        Error(tools.FindRows(path, ["Loose"], "Key", "CASE", []).Result, "invalid_input", "empty columns refused on exact lookup instead of returning rows without values");
        Error(tools.FindRows(path, ["Loose"], "Key", "CASE", [], keyMatch: "contains").Result, "invalid_input", "empty columns refused on loose lookup");
        Error(tools.FindRows(path, ["Loose"], "Key", "CASE", ["Owner"], headerMatch: "contains").Result, "invalid_input", "contains is not a header mode");
        Error(tools.FindRows(path, ["Loose"], "Key", "", ["Owner"], keyMatch: "contains").Result, "invalid_input", "empty contains key refused");
        Error(tools.FindRows(path, ["Loose"], "Key", "  ", ["Owner"], keyMatch: "trimmed").Result, "invalid_input", "whitespace-only trimmed key refused");
        Error(tools.FindRows(path, ["Loose"], "Key", "CASE", ["Owner"], filters: Enumerable.Range(0, 9).Select(i => new ColumnFilter("Region", "North")).ToArray()).Result, "invalid_input", "more than eight filters refused");
        Check(ErrorField(tools.FindRows(path, ["Loose"], "Key", "CASE", ["Owner"], format: "full").Result, "message") == "format must be table, compact or detailed.",
            "an unknown find_rows format names the argument and its allowed values");
        Check(ErrorField(tools.FindRows(path, ["Loose"], "Key", "CASE", ["Owner"], keyMatch: "fuzzy").Result, "message")!.StartsWith("keyMatch must be one of exact, trimmed,", StringComparison.Ordinal),
            "an unknown keyMatch lists the accepted modes");
        string legacyExport = Path.Combine(directory, "web-export.xls");
        File.WriteAllText(legacyExport, "<html><body><table><tr><td>synthetic</td></tr></table></body></html>");
        // A web export saved as .xls was refused as unsupported_format; it is now read as an
        // HTML document without Office, and find_rows explains that a one-cell table is not a sheet.
        var webExport = tools.Read(legacyExport).Result;
        Check(webExport.IsError != true && webExport.Content.OfType<TextContentBlock>().First().Text.Contains("\"contentFormat\":\"html\"", StringComparison.Ordinal)
            && webExport.Content.OfType<TextContentBlock>().First().Text.Contains("synthetic", StringComparison.Ordinal), "an HTML web export named .xls is read as a document (contentFormat html)");
        var notSheet = tools.FindRows(legacyExport, ["Sheet1"], "Key", "x", ["Owner"]).Result;
        Error(notSheet, "sheet_not_found", "find_rows on an HTML web export without a data table finds no sheet");
        Check(ErrorField(notSheet, "action")!.Contains("Read it as a document", StringComparison.Ordinal), "the find_rows refusal says the HTML file is read as a document");
        string ods = Path.Combine(directory, "calc.ods");
        File.WriteAllBytes(ods, [0x50, 0x4b, 0x03, 0x04]);
        var spreadsheet = tools.Inspect(ods).Result;
        Error(spreadsheet, "unsupported_format", "a still unsupported spreadsheet extension is an unsupported format, not a generic input error");
        Check(ErrorField(spreadsheet, "message")!.StartsWith(".ods is not supported", StringComparison.Ordinal) && ErrorField(spreadsheet, "action")!.Contains(".xlsx", StringComparison.Ordinal),
            "unsupported_format names a still unsupported extension and suggests saving as .xlsx");
        Check(Contract.Result("r", error: new ArgumentException("framework detail: secret")).Content.OfType<TextContentBlock>().Single().Text.Contains("Input is outside the supported bounds.", StringComparison.Ordinal),
            "an ArgumentException Folira did not write keeps the generic message");

        var first = Page(tools.FindRows(path, ["Loose"], "Key", "case-00", ["Owner"], pageSize: 2, headerMatch: "trimmed", keyMatch: "containsCaseInsensitive").Result);
        string cursor = Next(first)!;
        Error(tools.FindRows(path, ["Loose"], "Key", "case-00", ["Owner"], pageSize: 2, continuation: cursor, headerMatch: "trimmed", keyMatch: "contains").Result, "invalid_cursor", "continuation binds keyMatch");
        Error(tools.FindRows(path, ["Loose"], "Key", "case-00", ["Owner"], pageSize: 2, continuation: cursor, headerMatch: "trimmed", keyMatch: "containsCaseInsensitive", filters: [new("Region", "North")]).Result, "invalid_cursor", "continuation binds filters");
        var rows = Rows(first.GetProperty("items")).ToList();
        for (string? next = cursor; next is not null;)
        {
            var page = Page(tools.FindRows(path, ["Loose"], "Key", "case-00", ["Owner"], pageSize: 2, continuation: next, headerMatch: "trimmed", keyMatch: "containsCaseInsensitive").Result);
            rows.AddRange(Rows(page.GetProperty("items")));
            next = Next(page);
        }
        Check(rows.SequenceEqual([2, 3, 4, 5, 6]), "loose lookup pages cover every match exactly once");

        // The new matcher reproduces the legacy Find items exactly when used with exact modes.
        string legacyRoot = Path.Combine(directory, "legacy-parity");
        ReadingFixtures.Create(legacyRoot);
        string rich = Path.Combine(legacyRoot, "synthetic.xlsx");
        var queries = new (string[] Sheets, string Header, string Key, string[] Columns, int? HeaderRow, string KeyType)[]
        {
            (["Data", "Shifted"], "Key", "CASE-001", ["Status", "Owner"], null, "stored"),
            (["Ambiguous"], "Key", "CASE-001", ["Status"], null, "stored"),
            (["Ambiguous"], "Key", "CASE-001", ["Status"], 3, "stored"),
            (["DuplicateHeader"], "Key", "CASE-001", ["Status"], 1, "stored"),
            (["Data"], "Key", "CASE-DUP", ["Date", "Formula"], null, "stored"),
            (["Data"], "Missing", "CASE-001", ["Status"], null, "stored"),
            (["Data"], "Date", "1900-02-28", ["Key"], null, "date"),
        };
        int parity = 0;
        using (var reader = new WorkbookReader(rich))
            foreach (var q in queries)
                foreach (string format in new[] { "table", "compact", "detailed" })
                {
                    string legacy = JsonSerializer.Serialize(reader.Find(q.Sheets, q.Header, q.Key, q.Columns, q.HeaderRow, default, q.KeyType, format).ToArray());
                    string matched = JsonSerializer.Serialize(reader.FindMatching(q.Sheets, q.Header, q.Key, q.Columns, q.HeaderRow, default, q.KeyType, format).ToArray());
                    if (legacy != matched)
                        throw new InvalidOperationException("FAIL: exact FindMatching parity\n" + legacy + "\n" + matched);
                    parity++;
                }
        Check(parity == queries.Length * 3, "FindMatching with exact modes reproduces legacy find_rows items for " + parity + " query/format combinations");
        Check(Hash(path) == before, "lookup reads leave the source unchanged");
        return new { looseModes = TextMatch.ValueModes, legacyParityQueries = parity, filterLimit = 8 };
    }

    static async Task ProtocolChecks(string directory)
    {
        string path = Path.Combine(directory, "lookup.xlsx");
        var start = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions
        {
            Name = "Folira excel direct verification",
            Command = start.FileName,
            Arguments = start.ArgumentList.ToArray(),
            EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" },
            ShutdownTimeout = TimeSpan.FromSeconds(10)
        }));
        var list = await client.ListToolsAsync();
        string findSchema = list.Single(t => t.Name == "find_rows").JsonSchema.GetRawText();
        Check(new[] { "headerMatch", "keyMatch", "filters", "\"header\"", "\"value\"", "\"match\"" }.All(findSchema.Contains), "SDK discovers find_rows match modes and lowercase filter fields");
        var offList = await client.CallToolAsync("find_rows", new Dictionary<string, object?>
        {
            ["path"] = path,
            ["sheets"] = new[] { "Loose" },
            ["keyHeader"] = "Key",
            ["key"] = "CASE",
            ["columns"] = new[] { "Owner" },
            ["format"] = "full"
        });
        Check(ErrorField(offList, "code") == "invalid_input" && ErrorField(offList, "message") == "format must be table, compact or detailed.",
            "a value outside a schema enum still reaches Folira's validation over the SDK and is named in the error");
        var lookup = Items(await client.CallToolAsync("find_rows", new Dictionary<string, object?>
        {
            ["path"] = path,
            ["sheets"] = new[] { "Loose" },
            ["keyHeader"] = "key",
            ["key"] = "case-00",
            ["columns"] = new[] { "Owner" },
            ["headerMatch"] = "trimmedCaseInsensitive",
            ["keyMatch"] = "containsCaseInsensitive",
            ["filters"] = new[] { new { header = "region", value = "North" } }
        }));
        Check(lookup[0].GetProperty("matchCount").GetInt32() == 4 && lookup[0].GetProperty("filters")[0].GetProperty("match").GetString() == "exact",
            "SDK lookup with a filter whose omitted match defaults to exact");
        string inspectSchema = list.Single(t => t.Name == "inspect").JsonSchema.GetRawText();
        var structures = Items(await client.CallToolAsync("inspect", new Dictionary<string, object?> { ["path"] = Path.Combine(directory, "structures.xlsx"), ["detail"] = "structures", ["maxStructureItems"] = 2 }));
        Check(inspectSchema.Contains("detail") && inspectSchema.Contains("maxStructureItems") && structures[0].GetProperty("structure").GetString() == "definedNames" && structures[0].GetProperty("listed").GetInt32() == 2,
            "SDK discovers and applies inspect structure detail");
        string searchSchema = list.Single(t => t.Name == "search").JsonSchema.GetRawText();
        Check(new[] { "query", "match", "maxMatches", "contextCells", "contextChars", "headerRow" }.All(searchSchema.Contains), "SDK discovers search options");
        var search = Page(await client.CallToolAsync("search", new Dictionary<string, object?> { ["path"] = Path.Combine(directory, "search.xlsx"), ["query"] = "ALPHA" }));
        Check(search.GetProperty("items")[0].GetProperty("matchCount").GetInt32() == 4 && !search.TryGetProperty("metadata", out _) && !search.GetProperty("items")[0].TryGetProperty("matching", out _),
            "SDK value search defaults to containsCaseInsensitive; its stored/cached scope is documented, not repeated per response");
    }
}
