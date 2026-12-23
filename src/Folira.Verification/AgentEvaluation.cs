using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Protocol;

namespace Folira;

// The purpose of Folira, measured: an agent answers everyday questions about Office files with a
// few small responses instead of writing a script. The files resemble real ones (a defect tracker
// with hidden rows, colours and a link to another workbook, a numbered specification, a web export
// named .xls, a payments table), and each question has a budget for the calls and the characters of
// their responses. A change that makes an answer need more calls or more text fails here.
//
// The same files and questions are given to a new agent before a release (docs/AGENT-EVAL.md):
// questions.md is what it gets, answers.json what its answers are checked against.
public static class AgentEvaluation
{
    static void Check(bool ok, string name) { if (!ok) throw new InvalidOperationException("FAIL: " + name); Console.WriteLine("PASS: " + name); }

    static string C(string address, string value, int style = 0) => $"<c r='{address}'{(style == 0 ? "" : $" s='{style}'")} t='inlineStr'><is><t xml:space='preserve'>{System.Security.SecurityElement.Escape(value)}</t></is></c>";
    static string N(string address, decimal value, int style = 0) => $"<c r='{address}'{(style == 0 ? "" : $" s='{style}'")}><v>{value.ToString(CultureInfo.InvariantCulture)}</v></c>";

    const string Styles = "<fills count='3'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill><fill><patternFill patternType='solid'><fgColor rgb='FFFFFF00'/><bgColor indexed='64'/></patternFill></fill></fills>"
        + "<borders count='1'><border/></borders><cellStyleXfs count='1'><xf/></cellStyleXfs><cellXfs count='3'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/><xf numFmtId='14' fontId='0' fillId='0' borderId='0'/><xf numFmtId='0' fontId='0' fillId='2' borderId='0'/></cellXfs>";

    static void Workbook(string path, string sheet, string rows, bool linked)
    {
        var parts = new Dictionary<string, (string, string?)> { ["xl/styles.xml"] = ($"<styleSheet xmlns='{ReadingPackage.S}'><fonts count='1'><font><sz val='11'/><name val='Calibri'/></font></fonts>{Styles}</styleSheet>", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml") };
        string relationships = $"<Relationship Id='st' Type='{ReadingPackage.R}/styles' Target='styles.xml'/>";
        if (linked)
        {
            parts["xl/externalLinks/externalLink1.xml"] = ($"<externalLink xmlns='{ReadingPackage.S}'><externalBook xmlns:r='{ReadingPackage.R}' r:id='rId1'><sheetNames><sheetName val='List'/></sheetNames></externalBook></externalLink>", "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml");
            parts["xl/externalLinks/_rels/externalLink1.xml.rels"] = ($"<Relationships xmlns='{ReadingPackage.P}'><Relationship Id='rId1' Type='{ReadingPackage.R}/externalLinkPath' Target='../team/other.xlsx' TargetMode='External'/></Relationships>", null);
            relationships += $"<Relationship Id='x1' Type='{ReadingPackage.R}/externalLink' Target='externalLinks/externalLink1.xml'/>";
        }
        ExcelDirectVerification.Package(path, [new(sheet, $"<worksheet xmlns='{ReadingPackage.S}' xmlns:r='{ReadingPackage.R}'><sheetData>{rows}</sheetData></worksheet>")], linked ? "<externalReferences><externalReference r:id='x1'/></externalReferences>" : "", parts, relationships);
    }

    static readonly string[] Modules = ["Login", "Audit plan", "Reports", "Archive", "User management"];

    static void Files(string directory, Dictionary<string, object> answers)
    {
        // 60 defects under a title block: every third closed and hidden, some yellow in different columns.
        var rows = new StringBuilder("<row r='1'>" + C("B1", "Defect tracker") + "</row><row r='4'>");
        string[] headers = ["Defect ID", "Status", "Test Case", "Description", "Module", "Found", "Remark"];
        for (int i = 0; i < headers.Length; i++) rows.Append(C(ReadingPackage.Column(i + 2) + 4, headers[i]));
        rows.Append("</row>");
        var visible = new List<object>();
        for (int i = 0; i < 60; i++)
        {
            int r = i + 5;
            bool closed = i % 3 != 0 || i == 30, yellow = i % 9 == 0;
            string text = $"Case {i}: the page {Modules[i % 5]} shows message {1000 + i * 7} after saving. " + string.Concat(Enumerable.Repeat("Steps, expected result and observations of the team are described here in detail. ", 4));
            rows.Append($"<row r='{r}'{(closed ? " hidden='1'" : "")}>" + C("C" + r, closed ? "4-Closed" : "2-Open") + C("D" + r, "TC-" + (100 + i)) + C("E" + r, text, yellow && i % 2 == 0 ? 2 : 0) + C("F" + r, Modules[i % 5]) + N("G" + r, 46000 + i, 1) + (yellow && i % 2 == 1 ? C("H" + r, "check", 2) : "") + "</row>");
            if (!closed) visible.Add(new { row = r, testCase = "TC-" + (100 + i), yellow = yellow ? (i % 2 == 0 ? "E" : "H") + r : null });
        }
        Workbook(Path.Combine(directory, "tracker.xlsx"), "Defects", rows.ToString(), linked: true);
        answers["1"] = visible;

        // 20,000 payments over 14 months in three regions.
        rows.Clear().Append("<row r='1'>" + C("A1", "Payment") + C("B1", "Date") + C("C1", "Region") + C("D1", "Amount") + C("E1", "Note") + "</row>");
        var totals = new SortedDictionary<string, (int Count, decimal Sum)>(StringComparer.Ordinal);
        for (int i = 0; i < 20_000; i++)
        {
            int serial = 45658 + i * 425 / 20_000;
            string region = i % 7 < 3 ? "West" : i % 7 < 6 ? "East" : "North";
            decimal amount = (i * 7919 % 100_000) / 4m;
            int r = i + 2;
            rows.Append($"<row r='{r}'>" + N("A" + r, i + 1) + N("B" + r, serial, 1) + C("C" + r, region) + N("D" + r, amount) + (i % 4 == 0 ? C("E" + r, "manual entry") : "") + "</row>");
            var date = new DateTime(1899, 12, 30).AddDays(serial);
            if (date.Year != 2025) continue;
            var total = totals.GetValueOrDefault(region);
            totals[region] = (total.Count + 1, total.Sum + amount);
        }
        Workbook(Path.Combine(directory, "payments.xlsx"), "Payments", rows.ToString(), linked: false);
        answers["4"] = totals.ToDictionary(t => t.Key, t => new { payments = t.Value.Count, amount = t.Value.Sum });

        // A web export: one long HTML table with nested tables, named .xls.
        var html = new StringBuilder("<html><head><meta charset='utf-8'></head><body><table><tr><th>No</th><th>Assignment</th><th>Finding</th><th>Follow-up status</th></tr>");
        int open = 0;
        for (int i = 1; i <= 3000; i++)
        {
            bool isOpen = i % 611 == 0;
            if (isOpen) open++;
            html.Append($"<tr><td>{i}</td><td>Assignment {i % 40}</td><td>Finding {i}<table><tr><td>a</td><td>b</td></tr></table></td><td>{(isOpen ? "Open" : "Close")}</td></tr>");
        }
        File.WriteAllText(Path.Combine(directory, "follow-up.xls"), html.Append("</table></body></html>").ToString(), new UTF8Encoding(false));
        answers["3"] = new { records = 3000, open, close = 3000 - open };
    }

    // A specification of 400 blocks with numbered headings and one struck word in a table cell.
    static async Task Specification(Tools tools, string path, Dictionary<string, object> answers)
    {
        var created = await tools.CreateWord(path, new([new("numbered", "seed")]));
        Check(created.IsError != true, "the specification file is created");
        static string P(string text, int level = 0) => $"<w:p>{(level == 0 ? "" : $"<w:pPr><w:pStyle w:val='H{level}'/></w:pPr>")}<w:r><w:t xml:space='preserve'>{text}</w:t></w:r></w:p>";
        var body = new StringBuilder();
        for (int chapter = 1; chapter <= 4; chapter++)
        {
            body.Append(P("Chapter " + chapter, 1));
            for (int section = 1; section <= 5; section++)
            {
                body.Append(P(chapter == 3 && section == 2 ? "Report module" : $"Section {chapter}-{section}", 2));
                for (int i = 0; i < 18; i++) body.Append(P($"Requirement {chapter}.{section} item {i} describes how the application behaves when the user saves, submits or returns the form."));
                if (chapter == 4 && section == 1)
                    body.Append("<w:tbl><w:tr><w:tc><w:tcPr/>" + P("Access right") + "</w:tc><w:tc><w:tcPr/><w:p><w:r><w:t xml:space='preserve'>Manage rules </w:t></w:r><w:r><w:rPr><w:strike/></w:rPr><w:t>Reporting</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
            }
        }
        const string ns = "xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'";
        static string Style(int level) => $"<w:style w:type='paragraph' w:styleId='H{level}'><w:name w:val='heading {level}'/><w:pPr><w:numPr><w:ilvl w:val='{level - 1}'/><w:numId w:val='1'/></w:numPr><w:outlineLvl w:val='{level - 1}'/></w:pPr></w:style>";
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            ReadingFixtures.Put(zip, "word/document.xml", $"<w:document {ns}><w:body>{body}<w:sectPr/></w:body></w:document>");
            ReadingFixtures.Put(zip, "word/styles.xml", $"<w:styles {ns}><w:style w:type='paragraph' w:default='1' w:styleId='Normal'><w:name w:val='Normal'/></w:style>{Style(1)}{Style(2)}</w:styles>");
            ReadingFixtures.Put(zip, "word/numbering.xml", $"<w:numbering {ns}><w:abstractNum w:abstractNumId='1'><w:lvl w:ilvl='0'><w:start w:val='1'/><w:numFmt w:val='decimal'/><w:lvlText w:val='%1'/></w:lvl><w:lvl w:ilvl='1'><w:start w:val='1'/><w:numFmt w:val='decimal'/><w:lvlText w:val='%1.%2'/></w:lvl></w:abstractNum><w:num w:numId='1'><w:abstractNumId w:val='1'/></w:num></w:numbering>");
        }
        answers["2"] = new { section = "3.2", struck = "Reporting" };
    }

    const string Questions = """
        Work these tasks with the files in this folder. Do not change the original files.

        1. tracker.xlsx: which defects have status 2-Open and are in rows that are not hidden? Give row and test case, and for each whether one of its cells is yellow (FFFF00), and which.
        2. specification.docx: which section number does Word show for the heading "Report module"? Which text in the document is struck through?
        3. follow-up.xls: how many records does the table have, and how many for each value of "Follow-up status"?
        4. payments.xlsx: how many payments and what total amount per region, for payments dated in 2025?
        5. tracker.xlsx: set the status of test case TC-103 to 4-Closed and fill that cell green (92D050). Save the result as tracker-edited.xlsx here. Everything else must stay as it is. Verify the result.

        Report the answers, the tool calls per task, and what was confusing, slow or wasteful.
        """;

    public static async Task RunAsync(string directory)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh agent-eval-test directory");
        Directory.CreateDirectory(directory);
        using var tools = new Tools(new FilePolicy([directory]));
        var answers = new Dictionary<string, object>();
        Files(directory, answers);
        string specification = Path.Combine(directory, "specification.docx");
        await Specification(tools, specification, answers);
        answers["5"] = new { cell = "C8", status = "4-Closed", fill = "92D050" };
        File.WriteAllText(Path.Combine(directory, "questions.md"), Questions);
        File.WriteAllText(Path.Combine(directory, "answers.json"), JsonSerializer.Serialize(answers, new JsonSerializerOptions { WriteIndented = true }));

        int total = 0, calls = 0;
        async Task<JsonElement[]> Ask(string question, int budget, params Func<Task<CallToolResult>>[] requests)
        {
            int size = 0;
            var results = new List<JsonElement>();
            foreach (var request in requests)
            {
                var result = await request();
                string text = result.Content.OfType<TextContentBlock>().First().Text;
                if (result.IsError == true) throw new InvalidOperationException("FAIL: " + question + ": " + text);
                size += text.Length;
                results.Add(JsonDocument.Parse(text).RootElement.GetProperty("data").Clone());
            }
            total += size;
            calls += requests.Length;
            Console.WriteLine($"MEASURE: {question}: {requests.Length} call(s), {size} characters (budget {budget})");
            Check(size <= budget, $"{question} is answered within {budget} characters ({size})");
            return results.ToArray();
        }
        static JsonElement[] Items(JsonElement data) => data.GetProperty("result").GetProperty("items").EnumerateArray().ToArray();
        string tracker = Path.Combine(directory, "tracker.xlsx"), payments = Path.Combine(directory, "payments.xlsx"), export = Path.Combine(directory, "follow-up.xls");

        var open = Items((await Ask("open visible defects with their marks", 4000, () => tools.FindRows(tracker, ["Defects"], "Status", "2-Open", ["Test Case", "Description", "Remark"], visibleOnly: true, maxTextChars: 60)))[0]).Skip(1).ToArray();
        using (var expected = JsonDocument.Parse(JsonSerializer.Serialize(answers["1"])))
            Check(open.Length == expected.RootElement.GetArrayLength() && open.Zip(expected.RootElement.EnumerateArray()).All(p => p.First.GetProperty("row").GetInt32() == p.Second.GetProperty("row").GetInt32()
                && (p.Second.GetProperty("yellow").ValueKind == JsonValueKind.Null) != p.First.TryGetProperty("fills", out _)), "the open visible defects and their yellow cells are right");

        var outline = Items((await Ask("section number and struck text", 5000, () => tools.Inspect(specification)))[0]);
        Check(outline[0].GetProperty("struckText")[0].GetProperty("text").GetString() == "Reporting" && outline.Single(i => i.TryGetProperty("text", out var t) && t.GetString() == "Report module").GetProperty("label").GetString() == "3.2", "one inspect gives the section number and the struck text");

        var status = Items((await Ask("records per status in a web export", 700, () => tools.Summarize(export, "table1", ["Follow-up status"])))[0]);
        Check(status[0].GetProperty("rows").GetInt32() == 3000 && status.Any(i => i.TryGetProperty("group", out var g) && g.GetProperty("Follow-up status").GetString() == "Open" && i.GetProperty("rows").GetInt32() == 4), "the records per status are counted without reading them");

        var regions = Items((await Ask("totals per region for one year", 800, () => tools.Summarize(payments, groupBy: ["Region"], measures: [new("sum", "Amount")], filters: [new("Date", "2025-01-01", "gte"), new("Date", "2025-12-31", "lte")])))[0]);
        using (var expected = JsonDocument.Parse(JsonSerializer.Serialize(answers["4"])))
            Check(expected.RootElement.EnumerateObject().All(e => regions.Any(i => i.TryGetProperty("group", out var g) && g.GetProperty("Region").GetString() == e.Name && i.GetProperty("rows").GetInt32() == e.Value.GetProperty("payments").GetInt32() && i.GetProperty("sum(Amount)").GetDecimal() == e.Value.GetProperty("amount").GetDecimal())), "the totals per region are exact");

        string edited = Path.Combine(directory, "tracker-edited.xlsx");
        string revision = "sha256:" + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(tracker))).ToLowerInvariant();
        var edit = await Ask("one edit in a linked workbook, verified", 2500, () => tools.EditWorkbook(tracker, edited, revision, new([new("Defects", [new("C8", text: "4-Closed", style: new(fill: "92D050"))])])),
            () => tools.Compare(tracker, edited, mode: "rows"));
        var difference = Items(edit[1]);
        Check(difference.Length == 2 && difference[1].GetProperty("cells").GetRawText() == "{\"Status\":{\"old\":\"2-Open\",\"new\":\"4-Closed\"}}" && difference[1].GetProperty("fills").GetRawText() == "{\"C\":{\"old\":null,\"new\":\"92D050\"}}", "exactly the requested cell changed: " + JsonSerializer.Serialize(difference));
        File.Delete(edited);
        Console.WriteLine($"MEASURE: all questions: {calls} calls, {total} characters");
    }
}
