using System.Text.Json;
using ModelContextProtocol.Protocol;

namespace Folira;

// summarize, the comparing filters it shares with find_rows, and cut texts.
public static partial class ExcelDirectVerification
{
    static object SummaryChecks(string directory, Tools tools)
    {
        string path = ChangeBook(Path.Combine(directory, "summary.xlsx"), ("Sales", ChangeRow(1, false, "Sales report") + ChangeRow(3, false, "Date", "Region", "Amount\n(IDR)", "Note")
            + ChangeRow(4, false, "@46000", "West", "#10.5", "~first") + ChangeRow(5, false, "@46001.5", "East", "#20", "second") + ChangeRow(6, true, "@46030", "West", "#30", "")
            + ChangeRow(7, false, "@46031", "", "n/a", " ") + ChangeRow(8, false, "text", "West", "#0.1", "a longer note of the fifth row") + ChangeRow(10, false, "", "", "", "") + ChangeRow(11, false, "2025-12-09", "West", "15", ""), "visible"));
        JsonElement[] Ask(string[]? groupBy = null, SummaryMeasure[]? measures = null, ColumnFilter[]? filters = null, string dateBy = "day", string? orderBy = null, int top = 50, string? fillColor = null, bool visibleOnly = false)
            => Items(tools.Summarize(path, null, groupBy, measures, filters, dateBy, orderBy, top, fillColor: fillColor, visibleOnly: visibleOnly).Result).EnumerateArray().ToArray();
        static string Text(JsonElement[] items) => string.Join(";", items.Skip(1).Select(i => string.Join(",", i.GetProperty("group").EnumerateObject().Select(g => g.Value.ToString())) + "=" + string.Join(",", i.EnumerateObject().Skip(1).Select(p => p.Value.ToString()))));

        var regions = Ask(["region"], [new("sum", "Amount (IDR)"), new("average", "Amount (IDR)"), new("max", "Amount (IDR)")]);
        Check(regions[0].GetProperty("headerRow").GetInt32() == 3 && regions[0].GetProperty("rows").GetInt32() == 6 && regions[0].GetProperty("sum(Amount (IDR))").GetDecimal() == 75.6m && regions[0].GetProperty("notNumeric").GetProperty("sum(Amount (IDR))").GetInt32() == 1
            && Text(regions) == "West=4,55.6,13.9,30;East=1,20,20,20;=1,0,,", "groups with exact decimal sums; headers match whatever their case and line breaks; unusable cells are counted: " + Text(regions));
        Check(Text(Ask(["Date"], dateBy: "month", orderBy: "group")) == "2025-12=3;2026-01=2;text=1", "dates group by month: " + Text(Ask(["Date"], dateBy: "month", orderBy: "group")));
        Check(Text(Ask(["Region"], [new("sum", "Amount (IDR)")], orderBy: "sum(amount (idr))", top: 1)) == "West=4,55.6" && Ask(["Region"], top: 1)[0].GetProperty("listed").GetInt32() == 1, "orderBy a measure and top list the largest groups");
        var range = Ask(null, [new("min", "Date"), new("max", "Date"), new("distinct", "Region"), new("count", "Note")]);
        Check(range.Length == 1 && range[0].GetProperty("min(Date)").GetString() == "2025-12-09" && range[0].GetProperty("distinct(Region)").GetInt32() == 2 && range[0].GetProperty("count(Note)").GetInt32() == 3, "without groupBy one item answers: " + range[0].GetRawText());
        Check(Ask(["Region"], visibleOnly: true)[0].GetProperty("rows").GetInt32() == 5 && Ask(["Region"], fillColor: "FFFF00")[0].GetProperty("rows").GetInt32() == 1, "visibleOnly and fillColor choose the rows");
        int Rows(string header, string match, string value = "") => Ask(filters: [new(header, value, match)], measures: [new("count", "Date")])[0].GetProperty("rows").GetInt32();
        Check(Rows("Amount (IDR)", "gt", "10.5") == 3 && Rows("Amount (IDR)", "gte", "10.5") == 4 && Rows("Amount (IDR)", "lt", "1") == 1 && Rows("Amount (IDR)", "notEquals", "20.0") == 5 && Rows("Region", "blank") == 1 && Rows("Note", "notBlank") == 3, "numbers compare by value, blanks are blank or white space");
        Check(Rows("Date", "lte", "2025-12-10") == 3 && Rows("Date", "gt", "2025-12-10") == 2 && Rows("Date", "gt", "2025-12-10T11:00") == 3 && Rows("Date", "lt", "2025-12-10T13:00") == 3, "a date compares whole days, a date-time to the second");

        var profile = Ask();
        JsonElement Column(string header) => profile.Skip(1).Single(c => c.GetProperty("header").GetString() == header);
        Check(profile.Length == 5 && Column("Region").GetProperty("values").GetRawText() == "{\"West\":4,\"East\":1}" && Column("Region").GetProperty("filled").GetInt32() == 5 && Column("Date").GetProperty("type").GetProperty("date").GetInt32() == 4
            && Column("Amount (IDR)").GetProperty("sum").GetDecimal() == 60.6m, "without arguments summarize says what each column holds: " + string.Join(" ", profile.Select(p => p.GetRawText())));
        string Message(CallToolResult result) => ErrorField(result, "message")!;
        Check(Message(tools.Summarize(path, null, ["Regoin"]).Result) == "No header \"Regoin\" in \"Sales\". Row 3 has: \"Date\", \"Region\", \"Amount (IDR)\", \"Note\".", "a wrong header is answered with the headers there are");
        Error(tools.Summarize(path, filters: [new("Date", ">2025", "gt")]).Result, "invalid_input", "a comparison needs a number or an ISO date");
        Error(tools.Summarize(path, null, ["Region"], orderBy: "sum(Amount)").Result, "invalid_input", "orderBy names a requested measure");
        Error(tools.Summarize(path, null, ["Region"], [new("median", "Date")]).Result, "invalid_input", "an unknown measure is refused");

        var found = Items(tools.FindRows(path, ["Sales"], "Region", null, ["Date", "Note"], filters: [new("Date", "2025-12-09", "gte")], maxTextChars: 10).Result).EnumerateArray().ToArray();
        Check(found.Skip(1).Select(i => i.GetProperty("row").GetInt32()).SequenceEqual([4, 5, 6, 11]), "find_rows takes the same comparisons");
        Check(Items(tools.FindRows(path, ["Sales"], "Region", "null", ["Date"]).Result)[0].TryGetProperty("note", out _) && Items(tools.FindRows(path, ["Sales"], "Region", "null", ["Date"], filters: [new("Note", "", "notBlank")]).Result)[0].TryGetProperty("note", out _), "the text null as a key is answered with how to pass a null");
        var cut = Items(tools.Read(path, ranges: [new("Sales", "A4:D8")], maxTextChars: 10).Result);
        Check(cut[4].GetProperty("values")[3].GetString() == "a longer n..." && cut[4].GetProperty("clipped").GetRawText() == "[\"D\"]" && !cut[0].TryGetProperty("clipped", out _) && cut[0].GetProperty("values")[0].GetString() == "2025-12-09" && cut[1].GetProperty("values")[0].GetString() == "2025-12-10T12:00:00",
            "maxTextChars cuts long texts and names their columns; a date without a time is only a date");
        Error(tools.Read(path, ranges: [new("Sales", "A4:D8")], format: "compact", maxTextChars: 10).Result, "invalid_input", "maxTextChars belongs to the table format");
        string csv = Path.Combine(directory, "summary.csv");
        File.WriteAllText(csv, "Region;Amount;Date\nWest;10.5;2026-01-02\nEast;4;2025-12-31\nWest;1,5;2026-02-01\n");
        var text = Items(tools.Summarize(csv, groupBy: ["Region"], measures: [new("sum", "Amount")], filters: [new("Date", "2026-01-01", "gte")]).Result);
        Check(text[1].GetProperty("rows").GetInt32() == 2 && text[1].GetProperty("sum(Amount)").GetDecimal() == 10.5m && text[0].GetProperty("notNumeric").GetProperty("sum(Amount)").GetInt32() == 1, "plain numbers and ISO dates in CSV text count; 1,5 is reported, not guessed");
        Check(string.Join(";", Items(tools.Summarize(csv, groupBy: ["Date"], dateBy: "year", orderBy: "group").Result).EnumerateArray().Skip(1).Select(i => i.GetProperty("group").GetProperty("Date").GetString() + "=" + i.GetProperty("rows"))) == "2025=1;2026=2", "ISO dates in CSV text group by year");
        Error(tools.Summarize(csv, visibleOnly: true).Result, "invalid_input", "a CSV file has no hidden rows");
        return new { regions = regions.Length };
    }
}
