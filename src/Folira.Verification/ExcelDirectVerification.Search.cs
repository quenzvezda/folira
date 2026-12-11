using System.Diagnostics;
using System.IO.Compression;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using static Folira.ReadingPackage;

namespace Folira;

public static partial class ExcelDirectVerification
{
    // Goal 2: header-free value search with counts, bounded context and truncation.
    static object ValueSearchChecks(string directory, Tools tools)
    {
        string path = Path.Combine(directory, "search.xlsx");
        string notes = new string('n', 590) + " alpha tail";
        string orders =
            TextRow(1, "Order", "Customer", "Notes", "Date", "Amount") +
            $"<row r='2'>{Text("A2", "ORD-1")}{Text("B2", "Synthetic Alpha Ltd")}{Text("C2", notes)}{Number("D2", "46352", 1)}{Number("E2", "10")}</row>" +
            $"<row r='3'>{Text("A3", "ORD-2")}{Text("B3", "Beta")}{Text("C3", "no match")}{Number("D3", "46353", 1)}{Number("E3", "20")}</row>" +
            $"<row r='4'>{Text("A4", "ORD-3")}{Text("B4", "ALPHA beta")}<c r='C4' t='str'><f>\"alpha\"&amp;\"x\"</f><v>alphax</v></c></row>";
        string wide = "<row r='1'>" + string.Concat(Enumerable.Range(1, 40).Select(i => Text(Column(i) + "1", i == 20 ? "alpha in the middle" : "Cell " + i))) + "</row>";
        Package(path,
        [
            new("Orders", Sheet(orders)),
            new("Wide", Sheet(wide)),
            new("Hidden", Sheet(TextRow(1, "", "alpha hidden")), State: "hidden")
        ], parts: new() { ["xl/styles.xml"] = ($"<styleSheet xmlns='{S}'><cellXfs count='2'><xf numFmtId='0'/><xf numFmtId='14'/></cellXfs></styleSheet>", null) });
        string before = Hash(path);
        JsonElement Search(string query, string match = "containsCaseInsensitive", string[]? sheets = null, int? headerRow = null, int contextCells = 8, int contextChars = 200, int maxMatches = 500, int pageSize = 100, string? continuation = null)
            => Page(tools.SearchValues(path, query, sheets, match, headerRow, contextCells, contextChars, maxMatches, pageSize, continuation));
        JsonElement[] Summaries(JsonElement page) => page.GetProperty("items").EnumerateArray().Where(i => i.TryGetProperty("summary", out _)).ToArray();
        string[] Matches(JsonElement page) => page.GetProperty("items").EnumerateArray().Where(i => !i.TryGetProperty("summary", out _)).Select(i => i.GetProperty("sheet").GetString() + "!" + i.GetProperty("address").GetString()).ToArray();

        var all = Search("alpha");
        Check(Summaries(all).Select(s => s.GetProperty("sheet").GetString() + "=" + s.GetProperty("matchCount").GetInt32()).SequenceEqual(["Orders=4", "Wide=1", "Hidden=1"]) &&
            Matches(all).SequenceEqual(["Orders!B2", "Orders!C2", "Orders!B4", "Orders!C4", "Wide!T1", "Hidden!B1"]),
            "omitted sheets search every worksheet (hidden included) and per-sheet counts precede matches in worksheet order");
        Check(all.GetProperty("items").EnumerateArray().Single(i => i.TryGetProperty("address", out var a) && a.GetString() == "C4").GetProperty("cell").GetProperty("FormulaType").GetString() == "normal",
            "formula caches are searched and the cell keeps its formula metadata");
        Check(Summaries(all)[0].GetProperty("matching").GetString()!.Contains("not recalculated") && all.GetProperty("limitations").EnumerateArray().Any(l => l.GetString()!.Contains("formula text are not searched")),
            "value search states the stored/cached scope in summary and limitations");
        var date = Search("2026-11-26", sheets: ["Orders"]);
        var dateMatch = date.GetProperty("items")[1];
        Check(Summaries(date)[0].GetProperty("matchCount").GetInt32() == 1 && dateMatch.GetProperty("address").GetString() == "D2" && dateMatch.GetProperty("matchedOn").GetString() == "interpretation",
            "supported date interpretation is searchable and labelled matchedOn=interpretation");
        int Count(string query, string match) => Summaries(Search(query, match, ["Orders"]))[0].GetProperty("matchCount").GetInt32();
        Check(Count("Beta", "exact") == 1 && Count("beta", "caseInsensitive") == 1 && Count("beta", "containsCaseInsensitive") == 2 && Count("beta", "contains") == 1 && Count("beta", "exact") == 0,
            "value search match modes are explicit and distinct");

        var labelled = Search("synthetic alpha", headerRow: 1, sheets: ["Orders"]);
        var hit = labelled.GetProperty("items")[1];
        var context = hit.GetProperty("rowContext");
        var longNote = context.GetProperty("cells").EnumerateArray().Single(c => c.GetProperty("Address").GetString() == "C2");
        Check(hit.GetProperty("header").GetString() == "Customer" && hit.GetProperty("locator").GetString() == "xl/worksheets/sheet1.xml#B2" && hit.GetProperty("rowLocator").GetString() == "xl/worksheets/sheet1.xml#row:2",
            "header row labels the matched column and locators follow existing conventions");
        Check(longNote.GetProperty("header").GetString() == "Notes" && longNote.GetProperty("ValueTruncated").GetBoolean() && longNote.GetProperty("ValueLength").GetInt32() == notes.Length &&
            longNote.GetProperty("Value").GetString()!.Length == 200 && context.GetProperty("populatedCells").GetInt32() == 4 && !context.GetProperty("truncated").GetBoolean(),
            "row context shortens long values explicitly with their full length");
        var noteHit = Search("alpha tail", sheets: ["Orders"]).GetProperty("items")[1];
        Check(noteHit.GetProperty("cell").GetProperty("Value").GetString() == notes, "the matched cell itself is returned whole, never shortened");
        var wideHit = Search("alpha", sheets: ["Wide"], contextCells: 3).GetProperty("items")[1].GetProperty("rowContext");
        Check(wideHit.GetProperty("populatedCells").GetInt32() == 39 && wideHit.GetProperty("listed").GetInt32() == 3 && wideHit.GetProperty("truncated").GetBoolean() &&
            wideHit.GetProperty("cells").GetArrayLength() == 3, "contextCells bounds row context with explicit truncation");
        Check(Search("alpha", sheets: ["Wide"], contextCells: 0).GetProperty("items")[1].GetProperty("rowContext").GetProperty("cells").GetArrayLength() == 0, "contextCells 0 returns locators without context");

        var capped = Search("alpha", maxMatches: 3);
        var cappedSummaries = Summaries(capped);
        Check(Matches(capped).Length == 3 && cappedSummaries[0].GetProperty("listed").GetInt32() == 3 && cappedSummaries[0].GetProperty("truncated").GetBoolean() &&
            cappedSummaries[0].GetProperty("reason").GetString() == "max_matches" && cappedSummaries[1].GetProperty("matchCount").GetInt32() == 1 && cappedSummaries[1].GetProperty("listed").GetInt32() == 0 &&
            cappedSummaries[2].GetProperty("truncated").GetBoolean(), "maxMatches truncation keeps complete counts and marks unlisted matches per sheet");
        var boundary = Summaries(Search("alpha", maxMatches: 4));
        Check(!boundary[0].GetProperty("truncated").GetBoolean() && boundary[0].GetProperty("listed").GetInt32() == 4 && boundary[1].GetProperty("listed").GetInt32() == 0 && boundary[1].GetProperty("truncated").GetBoolean(),
            "maxMatches boundary exactly at a sheet's count leaves that sheet untruncated");

        string unpaged = JsonSerializer.Serialize(all.GetProperty("items"));
        var collected = new List<JsonElement>();
        var first = Search("alpha", pageSize: 2);
        collected.AddRange(first.GetProperty("items").EnumerateArray());
        string cursor = Next(first)!;
        Error(tools.SearchValues(path, "alpha", match: "contains", pageSize: 2, continuation: cursor), "invalid_cursor", "search continuation binds match mode");
        Error(tools.SearchValues(path, "alpha", contextCells: 2, pageSize: 2, continuation: cursor), "invalid_cursor", "search continuation binds context options");
        for (string? next = cursor; next is not null;)
        {
            var page = Search("alpha", pageSize: 2, continuation: next);
            collected.AddRange(page.GetProperty("items").EnumerateArray());
            next = Next(page);
        }
        Check(JsonSerializer.Serialize(collected) == unpaged, "paged value search reproduces the unpaged item sequence exactly once");

        Error(tools.SearchValues(path, ""), "invalid_input", "empty query refused");
        Error(tools.SearchValues(path, "   ", match: "trimmed"), "invalid_input", "whitespace-only trimmed query refused");
        Error(tools.SearchValues(path, "alpha", match: "regex"), "invalid_input", "unknown search match refused");
        Error(tools.SearchValues(path, "alpha", contextChars: 5), "invalid_input", "contextChars bound enforced");
        Error(tools.SearchValues(path, "alpha", maxMatches: 0), "invalid_input", "maxMatches bound enforced");
        Error(tools.SearchValues(path, "alpha", ["Orders", "Orders"]), "invalid_input", "duplicate sheets refused");
        Error(tools.SearchValues(path, "alpha", ["Missing"]), "sheet_not_found", "unknown sheet refused before scanning");
        using (var missing = JsonDocument.Parse(tools.SearchValues(path, "alpha", ["Missing"]).Content.OfType<TextContentBlock>().First().Text))
        {
            string message = missing.RootElement.GetProperty("error").GetProperty("message").GetString()!;
            Check(message.Contains("\"Missing\"") && message.Contains("\"Orders\""), "sheet_not_found names the requested sheet and the existing worksheets");
        }
        Check(Hash(path) == before, "value search leaves the source unchanged");

        string changing = Path.Combine(directory, "search-changing.xlsx");
        File.Copy(path, changing);
        string changingCursor = Next(Page(tools.SearchValues(changing, "alpha", pageSize: 2)))!;
        using (var zip = ZipFile.Open(changing, ZipArchiveMode.Update))
            ReadingFixtures.Put(zip, "xl/worksheets/sheet3.xml", Sheet(TextRow(1, "", "alpha changed")));
        Error(tools.SearchValues(changing, "alpha", pageSize: 2, continuation: changingCursor), "stale_revision", "search continuation refuses a changed source");

        // Streaming bound on the 100,000-row synthetic fixture: only one row is materialized at a time.
        string large = Path.Combine(directory, "search-large");
        Fixture.Create(large, 100000);
        string largePath = Path.Combine(large, "synthetic.xlsx");
        var timer = Stopwatch.StartNew();
        var exactLarge = Page(tools.SearchValues(largePath, "ITEM-099999", match: "exact"));
        double exactMs = timer.Elapsed.TotalMilliseconds;
        timer.Restart();
        var prefixLarge = Page(tools.SearchValues(largePath, "item-0999", maxMatches: 50, contextCells: 2));
        double prefixMs = timer.Elapsed.TotalMilliseconds;
        Check(exactLarge.GetProperty("items")[0].GetProperty("matchCount").GetInt32() == 1 && exactLarge.GetProperty("items")[1].GetProperty("address").GetString() == "A100000",
            "100,000-row fixture exact search finds the last key");
        Check(prefixLarge.GetProperty("items")[0].GetProperty("matchCount").GetInt32() == 100 && prefixLarge.GetProperty("items")[0].GetProperty("listed").GetInt32() == 50 &&
            prefixLarge.GetProperty("items").GetArrayLength() == 51, "100,000-row fixture search counts all 100 prefix matches and lists the capped 50");
        using var process = Process.GetCurrentProcess();
        return new { largeFixtureRows = 100000, exactSearchMs = exactMs, cappedPrefixSearchMs = prefixMs, workingSetBytesAfter = process.WorkingSet64, method = "same process, OS cache not flushed, two streaming passes per sheet" };
    }
}
