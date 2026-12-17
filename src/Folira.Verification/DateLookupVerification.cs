using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using static Folira.ReadingPackage;

namespace Folira;

// Synthetic typed-date lookup regression coverage; no Office activation or user data.
public static class DateLookupVerification
{
    static void Check(bool value, string message) { if (!value) throw new InvalidOperationException("FAIL: " + message); Console.WriteLine("PASS: " + message); }
    static JsonElement Data(CallToolResult result)
    {
        using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true) throw new InvalidOperationException(json.RootElement.ToString());
        return json.RootElement.GetProperty("data").Clone();
    }
    static JsonElement Items(CallToolResult result) => Data(result).GetProperty("result").GetProperty("items");
    static void Error(CallToolResult result, string code)
    {
        using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        Check(result.IsError == true && json.RootElement.GetProperty("error").GetProperty("code").GetString() == code, "date lookup structured " + code);
    }
    static string Hash(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
    static string Text(string address, string value) => $"<c r='{address}' t='inlineStr'><is><t>{System.Security.SecurityElement.Escape(value)}</t></is></c>";
    static string Row(int row, string date, string label) => $"<row r='{row}'>{date}{Text("B" + row, label)}</row>";
    static void Fixture(string path, bool date1904)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        const string c = "http://schemas.openxmlformats.org/package/2006/content-types";
        ReadingFixtures.Put(zip, "[Content_Types].xml", $"<Types xmlns='{c}'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/><Override PartName='/xl/styles.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'/>" + string.Concat(Enumerable.Range(1, 4).Select(i => $"<Override PartName='/xl/worksheets/sheet{i}.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>")) + "</Types>");
        ReadingFixtures.Put(zip, "_rels/.rels", $"<Relationships xmlns='{P}'><Relationship Id='office' Type='{R}/officeDocument' Target='xl/workbook.xml'/></Relationships>");
        ReadingFixtures.Put(zip, "xl/workbook.xml", $"<workbook xmlns='{S}' xmlns:r='{R}'><workbookPr date1904='{(date1904 ? 1 : 0)}'/><sheets>" + string.Concat(new[] { "Data", "Shifted", "Ambiguous", "DuplicateHeader" }.Select((name, i) => $"<sheet name='{name}' sheetId='{i + 1}' r:id='s{i + 1}'/>")) + "</sheets></workbook>");
        ReadingFixtures.Put(zip, "xl/_rels/workbook.xml.rels", $"<Relationships xmlns='{P}'>" + string.Concat(Enumerable.Range(1, 4).Select(i => $"<Relationship Id='s{i}' Type='{R}/worksheet' Target='worksheets/sheet{i}.xml'/>")) + $"<Relationship Id='styles' Type='{R}/styles' Target='styles.xml'/></Relationships>");
        ReadingFixtures.Put(zip, "xl/styles.xml", $"<styleSheet xmlns='{S}'><numFmts count='1'><numFmt numFmtId='164' formatCode='[$-409]d-mmm-yy'/></numFmts><cellXfs count='5'><xf numFmtId='0'/><xf numFmtId='14'/><xf numFmtId='20'/><xf numFmtId='46'/><xf numFmtId='164'/></cellXfs></styleSheet>");
        string serial = date1904 ? "44890" : "46352";
        string Num(int row, string value, int style = 1, string? formula = null) => $"<c r='A{row}' s='{style}'>{(formula is null ? "" : "<f>" + formula + "</f>")}<v>{value}</v></c>";
        string Iso(int row, string value) => $"<c r='A{row}' t='d'><v>{value}</v></c>";
        string rows = Row(1, Text("A1", "Date"), "Label") +
            Row(2, Num(2, serial), "Serial") + Row(3, Num(3, serial + ".5"), "Fraction") +
            Row(4, Num(4, serial, 0), "Unformatted number") + Row(5, Text("A5", "2026-11-26"), "Text date") +
            Row(6, Iso(6, "2026-11-26"), "ISO date") + Row(7, Iso(7, "2026-11-26T23:59:59.1234567"), "ISO local datetime") +
            Row(8, Iso(8, "2026-11-26T01:00:00Z"), "ISO UTC excluded") + Row(9, Iso(9, "2026-11-26T01:00:00+07:00"), "ISO offset excluded") +
            Row(10, Num(10, "0.5", 2), "Time only") + Row(11, Num(11, serial, 3), "Duration") + Row(12, Num(12, serial, 4), "Unsupported locale format") +
            Row(13, Num(13, serial, 1, "DATE(2026,11,26)"), "Cached formula") + Row(14, "<c r='A14' s='1'><f>DATE(2026,11,26)</f></c>", "Uncached formula") +
            Row(15, Num(15, "60"), "Serial60") + Row(16, Num(16, "59"), "Serial59") + Row(17, Num(17, "61"), "Serial61") +
            Row(18, Iso(18, "2026-02-30"), "Invalid date") + Row(19, Iso(19, "2026-11-26T24:00:00"), "Invalid clock") +
            Row(20, Iso(20, "2026-11-26T12:00:00.12345678"), "Unsupported precision") + Row(21, Iso(21, " 2026-11-26"), "Whitespace excluded");
        ReadingFixtures.Put(zip, "xl/worksheets/sheet1.xml", $"<worksheet xmlns='{S}'><sheetData>{rows}</sheetData></worksheet>");
        ReadingFixtures.Put(zip, "xl/worksheets/sheet2.xml", $"<worksheet xmlns='{S}'><sheetData><row r='4'>{Text("B4", "Date")}{Text("D4", "Label")}</row><row r='5'><c r='B5' s='1'><v>{serial}</v></c>{Text("D5", "Shifted")}</row></sheetData></worksheet>");
        ReadingFixtures.Put(zip, "xl/worksheets/sheet3.xml", $"<worksheet xmlns='{S}'><sheetData>{Row(2, Text("A2", "Date"), "Label")}{Row(3, Text("A3", "Date"), "Label")}{Row(4, Num(4, serial), "Ambiguous date")}</sheetData></worksheet>");
        ReadingFixtures.Put(zip, "xl/worksheets/sheet4.xml", $"<worksheet xmlns='{S}'><sheetData><row r='1'>{Text("A1", "Date")}{Text("B1", "Date")}{Text("C1", "Label")}</row></sheetData></worksheet>");
    }
    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh date lookup evidence directory");
        Directory.CreateDirectory(directory);
        string p = Path.Combine(directory, "dates1900.xlsx"), p4 = Path.Combine(directory, "dates1904.xlsx");
        Fixture(p, false); Fixture(p4, true); string before = Hash(p), before4 = Hash(p4);
        using var tools = new Tools(new FilePolicy([directory]));
        JsonElement Find(string path, string key = "2026-11-26", string[]? sheets = null, int? header = null, string keyType = "date") => Items(tools.FindRows(path, sheets ?? ["Data"], "Date", key, ["Label"], headerRow: header, keyType: keyType).Result);
        foreach (string path in new[] { p, p4 })
        {
            var items = Find(path); var summary = items[0];
            Check(summary.GetProperty("status").GetString() == "duplicate_key" && summary.GetProperty("matchCount").GetInt32() == 5, "typed dates count all five supported matches before pagination: " + Path.GetFileName(path));
            Check(items.EnumerateArray().Skip(1).Select(i => i.GetProperty("row").GetInt32()).SequenceEqual([2, 3, 6, 7, 13]), "serial/fraction/local-ISO/cached-formula match; text/numeric/time/duration/unsupported/uncached/timezone cells excluded");
            Check(!summary.TryGetProperty("matching", out _) && ServerGuide.Instructions.Contains("formula results can be stale"), "cache freshness is stated once in the server instructions, not per lookup");
        }
        var priorCulture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = new CultureInfo("id-ID");
            Check(Find(p)[0].GetProperty("matchCount").GetInt32() == 5, "date lookup is invariant under Indonesian process culture");
        }
        finally { CultureInfo.CurrentCulture = priorCulture; }
        Check(Find(p, "46352", keyType: "stored")[0].GetProperty("matchCount").GetInt32() == 5, "legacy stored key still matches exact raw decoded string regardless of date style");
        Check(Find(p, "2026-11-26", keyType: "stored")[0].GetProperty("matchCount").GetInt32() == 2, "legacy stored lookup retains exact text/typed-ISO date matching");
        Check(Find(p, "1900-02-28")[0].GetProperty("matchCount").GetInt32() == 1 && Find(p, "1900-03-01")[0].GetProperty("matchCount").GetInt32() == 1, "1900 serial59/61 do not include fictional serial60");
        Check(Find(p4, "1904-03-01")[0].GetProperty("matchCount").GetInt32() == 1, "1904 serial60 is a real date and remains eligible");
        Check(Find(p, sheets: ["Data", "Shifted"]).EnumerateArray().Where(i => i.TryGetProperty("summary", out _)).Select(i => i.GetProperty("headerRow").GetInt32()).SequenceEqual([1, 4]), "typed date lookup supports different header positions across sheets");
        Check(Find(p, sheets: ["Ambiguous"])[0].GetProperty("status").GetString() == "ambiguous_header", "date lookup preserves ambiguous header refusal");
        Check(Find(p, sheets: ["Ambiguous"], header: 3)[0].GetProperty("matchCount").GetInt32() == 1, "explicit header resolves date lookup ambiguity");
        Check(Find(p, sheets: ["DuplicateHeader"], header: 1)[0].GetProperty("status").GetString() == "ambiguous_header", "date lookup preserves duplicate header refusal");
        foreach (string invalid in new[] { "1900-02-29", "2026-02-30", "2026-1-26", "26-Nov-2026", "2026-11-26T00:00:00", " 2026-11-26", "2026-11-26Z" })
            Error(tools.FindRows(p, ["Data"], "Date", invalid, ["Label"], keyType: "date").Result, "invalid_input");
        Error(tools.FindRows(p, ["Data"], "Date", "2026-11-26", ["Label"], keyType: "Date").Result, "invalid_input");
        var start = Office.StartInfo("serve", "--root", directory);
        await using (var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira typed date verification", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) })))
        {
            Check((await client.ListToolsAsync()).Single(t => t.Name == "find_rows").JsonSchema.GetRawText().Contains("keyType"), "SDK discovers typed-date lookup option");
            var args = new Dictionary<string, object?> { ["path"] = p, ["sheets"] = new[] { "Data" }, ["keyHeader"] = "Date", ["key"] = "2026-11-26", ["columns"] = new[] { "Label" }, ["keyType"] = "date", ["pageSize"] = 2 };
            var first = Data(await client.CallToolAsync("find_rows", args));
            var fullArgs = new Dictionary<string, object?>(args) { ["columns"] = new[] { "Date", "Label" } };
            var table = Data(await client.CallToolAsync("find_rows", fullArgs)).GetProperty("result");
            fullArgs["format"] = "compact";
            var compact = Data(await client.CallToolAsync("find_rows", fullArgs)).GetProperty("result");
            fullArgs["format"] = "detailed";
            var detailed = Data(await client.CallToolAsync("find_rows", fullArgs)).GetProperty("result");
            var compactRow = compact.GetProperty("items")[1];
            var detailedRow = detailed.GetProperty("items")[1];
            Check(compactRow.GetProperty("locator").GetString() == detailedRow.GetProperty("locator").GetString(), "SDK compact lookup preserves the matched row locator");
            var compactDate = compactRow.GetProperty("values")[0].GetProperty("cell");
            var detailedDate = detailedRow.GetProperty("values")[0].GetProperty("cell");
            Check(compactDate.GetProperty("Interpretation").GetString() == detailedDate.GetProperty("Interpretation").GetString() &&
                compactDate.GetProperty("Value").GetString() == detailedDate.GetProperty("Value").GetString() &&
                !compactDate.TryGetProperty("Semantics", out _) && detailedDate.TryGetProperty("Semantics", out _) &&
                compact.GetProperty("items").GetRawText().Length < detailed.GetProperty("items").GetRawText().Length, "compact SDK search keeps the typed date and reduces item bytes");
            var tableRow = table.GetProperty("items")[1];
            var tableNote = tableRow.GetProperty("notes").GetProperty("Date");
            Check(tableRow.GetProperty("row").GetInt32() == detailedRow.GetProperty("row").GetInt32() && tableRow.GetProperty("values").GetProperty("Date").GetString() == detailedDate.GetProperty("Interpretation").GetString() &&
                tableNote.GetProperty("Value").GetString() == detailedDate.GetProperty("Value").GetString() && tableNote.GetProperty("InterpretationStatus").GetString() == detailedDate.GetProperty("InterpretationStatus").GetString() &&
                tableRow.GetProperty("values").GetProperty("Label").ValueKind == JsonValueKind.String && table.GetProperty("items").GetRawText().Length < compact.GetProperty("items").GetRawText().Length,
                "SDK find_rows defaults to table: the date shows its interpretation, the note keeps the stored serial and interpretation status, and items are smaller than compact");
            string cursor = first.GetProperty("result").GetProperty("pagination").Next()!;
            Error(await client.CallToolAsync("find_rows", new Dictionary<string, object?>(args) { ["continuation"] = cursor, ["format"] = "detailed" }), "invalid_cursor");
            var changed = new Dictionary<string, object?>(args) { ["continuation"] = cursor, ["keyType"] = "stored" };
            Error(await client.CallToolAsync("find_rows", changed), "invalid_cursor");
            changed["keyType"] = "date"; changed["key"] = "2026-11-27";
            Error(await client.CallToolAsync("find_rows", changed), "invalid_cursor");
            var rows = first.GetProperty("result").GetProperty("items").EnumerateArray().Where(i => i.TryGetProperty("row", out _)).Select(i => i.GetProperty("row").GetInt32()).ToList();
            string? next = cursor;
            do
            {
                args["continuation"] = next;
                var page = Data(await client.CallToolAsync("find_rows", args)).GetProperty("result");
                rows.AddRange(page.GetProperty("items").EnumerateArray().Where(i => i.TryGetProperty("row", out _)).Select(i => i.GetProperty("row").GetInt32()));
                next = page.GetProperty("pagination").Next();
            } while (next is not null);
            Check(rows.SequenceEqual([2, 3, 6, 7, 13]), "SDK pagination returns every typed-date match exactly once");
            args.Remove("continuation"); args["expectedRevision"] = "sha256:stale";
            Error(await client.CallToolAsync("find_rows", args), "stale_revision");
            args.Remove("expectedRevision"); string changing = Path.Combine(directory, "changing.xlsx"); File.Copy(p, changing); args["path"] = changing;
            var changingPage = Data(await client.CallToolAsync("find_rows", args)); args["continuation"] = changingPage.GetProperty("result").GetProperty("pagination").Next();
            using (var zip = ZipFile.Open(changing, ZipArchiveMode.Update)) { using var reader = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open()); string xml = reader.ReadToEnd(); reader.Dispose(); ReadingFixtures.Put(zip, "xl/worksheets/sheet1.xml", xml.Replace(">Serial<", ">Changed<")); }
            Error(await client.CallToolAsync("find_rows", args), "stale_revision");
        }
        Check(Hash(p) == before && Hash(p4) == before4, "date lookup direct/SDK paths preserve original sources");
        await File.WriteAllTextAsync(Path.Combine(directory, "date-lookup.json"), JsonSerializer.Serialize(new { status = "pass", scope = "synthetic direct and official SDK typed-date lookup; no native Office", supportedKey = "yyyy-MM-dd Gregorian; whole timezone-free calendar day", expectedRows = new[] { 2, 3, 6, 7, 13 }, dateSystems = new[] { 1900, 1904 }, sourceHashesUnchanged = true }, Program.Json));
    }
}
