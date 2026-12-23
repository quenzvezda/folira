using System.Text.Json;
using static Folira.ReadingPackage;

namespace Folira;

// Fill colours and hidden rows in read, search, inspect and find_rows. The tinted colours are
// those Microsoft Excel reported (Interior.Color) for the same theme colours and tints.
public static partial class ExcelDirectVerification
{
    static object FillChecks(string directory, Tools tools)
    {
        const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        static string Solid(string color) => $"<fill><patternFill patternType='solid'><fgColor {color}/><bgColor indexed='64'/></patternFill></fill>";
        // Colour of the format's fill and what read shows; null = no fill.
        (string Fill, string? Shown)[] fills =
        [
            ("<fill><patternFill patternType='none'/></fill>", null),
            ("<fill><patternFill patternType='gray125'/></fill>", null),
            (Solid("rgb='FFFFFF00'"), "FFFF00"),
            (Solid("theme='0'"), "FFFFFF"),
            (Solid("theme='1'"), "000000"),
            (Solid("theme='2' tint='-0.0999786370433668'"), "DDD9C4"),
            (Solid("theme='3' tint='-0.249977111117893'"), "16365C"),
            (Solid("theme='3' tint='0.399975585192419'"), "538DD5"),
            (Solid("theme='4' tint='0.799981688894314'"), "DCE6F1"),
            (Solid("theme='5' tint='-0.499984740745262'"), "632523"),
            (Solid("theme='6' tint='0.399975585192419'"), "C4D79B"),
            (Solid("theme='7' tint='-0.749992370372631'"), "1F1728"),
            (Solid("theme='8' tint='0.0499893185216834'"), "52B1C9"),
            (Solid("theme='9' tint='0.599993896298105'"), "FCD5B4"),
            (Solid("theme='1' tint='0.149998474074526'"), "262626"),
            (Solid("theme='0' tint='-0.499984740745262'"), "808080"),
            (Solid("theme='10' tint='0.0499893185216834'"), "0D0DFF"),
            (Solid("theme='11' tint='0.399975585192419'"), "FF1AFF"),
            (Solid("indexed='13'"), "FFFF00"),
            (Solid("indexed='64'"), "FFFFFF"),
            (Solid("theme='40'"), "unknown"),
            ("<fill><patternFill patternType='darkGrid'><fgColor rgb='FFFF0000'/><bgColor rgb='FF92D050'/></patternFill></fill>", "92D050"),
            ("<fill><gradientFill degree='90'><stop position='0'><color rgb='FFFF0000'/></stop></gradientFill></fill>", "gradient"),
        ];
        string styles = $"<styleSheet xmlns='{S}'><fills count='{fills.Length}'>{string.Concat(fills.Select(f => f.Fill))}</fills><cellXfs count='{fills.Length}'>{string.Concat(fills.Select((_, i) => $"<xf numFmtId='0' fillId='{i}'/>"))}</cellXfs></styleSheet>";
        string scheme = string.Concat(new[] { "dk1:000000", "lt1:FFFFFF", "dk2:1F497D", "lt2:EEECE1", "accent1:4F81BD", "accent2:C0504D", "accent3:9BBB59", "accent4:8064A2", "accent5:4BACC6", "accent6:F79646", "hlink:0000FF", "folHlink:800080" }
            .Select(c => c.Split(':')).Select(c => c[0] is "dk1" or "lt1" ? $"<a:{c[0]}><a:sysClr val='window' lastClr='{c[1]}'/></a:{c[0]}>" : $"<a:{c[0]}><a:srgbClr val='{c[1]}'/></a:{c[0]}>"));
        static string Cell(string address, string value, int style = 0) => value.Length == 0 ? $"<c r='{address}' s='{style}'/>" : $"<c r='{address}' s='{style}' t='inlineStr'><is><t>{value}</t></is></c>";
        // Row 3 is yellow in B, C (blank) and D; row 4 is hidden and yellow in E only; row 5 hidden without fill; row 7 hidden without cells.
        string rows = TextRow(1, "Key", "Status", "Note", "Owner", "Extra")
            + $"<row r='2'>{Cell("A2", "D-1")}{Cell("B2", "Open", 3)}{Cell("D2", "Ani", 21)}</row>"
            + $"<row r='3'>{Cell("A3", "D-2")}{Cell("B3", "Open", 2)}{Cell("C3", "", 2)}{Cell("D3", "Budi", 2)}{Cell("E3", "x", 21)}</row>"
            + $"<row r='4' hidden='1'>{Cell("A4", "D-3")}{Cell("B4", "Closed")}{Cell("E4", "y", 18)}</row>"
            + $"<row r='5' hidden='true'>{Cell("A5", "D-4")}{Cell("B5", "Closed")}</row><row r='6'>{Cell("B6", "no key", 2)}</row><row r='7' hidden='1'/>";
        string Build(string name, string? theme)
        {
            string file = Path.Combine(directory, name);
            var parts = new Dictionary<string, (string, string?)> { ["xl/styles.xml"] = (styles, null) };
            if (theme is not null) parts["xl/theme/theme1.xml"] = (theme, null);
            Package(file, [new("Tracker", Sheet(rows)), new("Colours", Sheet(string.Concat(fills.Select((_, i) => $"<row r='{i + 1}'>{Cell("A" + (i + 1), "c", i)}</row>"))))], "", parts,
                $"<Relationship Id='st' Type='{R}/styles' Target='styles.xml'/><Relationship Id='th' Type='{R}/theme' Target='theme/theme1.xml'/>");
            return file;
        }
        string path = Build("fills.xlsx", $"<a:theme xmlns:a='{A}'><a:themeElements><a:clrScheme name='Office'>{scheme}</a:clrScheme></a:themeElements></a:theme>"), before = Hash(path);
        string?[] Colours(string file) => Items(tools.Read(file, ranges: [new("Colours", "A1:A" + fills.Length)], format: "compact").Result).EnumerateArray()
            .Select(i => i.GetProperty("cell").TryGetProperty("FillColor", out var color) ? color.GetString() : null).ToArray();
        var colours = Colours(path);
        var wrong = fills.Select((f, i) => (Index: i, f.Shown, Actual: colours[i])).Where(c => c.Shown != c.Actual).ToArray();
        Check(wrong.Length == 0, "fills are the colours Excel shows: RGB, theme, tint, palette, automatic, pattern, gradient" + string.Concat(wrong.Select(w => $" [{w.Index}: {w.Shown} actual {w.Actual}]")));
        foreach (string? theme in new[] { null, "<broken" })
        {
            var plain = Colours(Build(theme is null ? "fills-no-theme.xlsx" : "fills-broken-theme.xlsx", theme));
            Check(plain[2] == "FFFF00" && plain[3] == "unknown" && plain[8] == "unknown", "a missing or damaged theme leaves its colours unknown and the workbook readable");
        }

        var read = Items(tools.Read(path, ranges: [new("Tracker", "A1:E7")]).Result);
        string? Raw(JsonElement item, string name) => item.TryGetProperty(name, out var value) ? value.GetRawText() : null;
        Check(Raw(read[0], "fills") is null && Raw(read[1], "fills") == "{\"D\":\"92D050\"}" && Raw(read[2], "fills") == "{\"B:D\":\"FFFF00\",\"E\":\"92D050\"}" && Raw(read[3], "fills") == "{\"E\":\"FFFF00\"}",
            "read lists fills by column, neighbours as one range, and leaves white out");
        Check(read.EnumerateArray().Select(i => Raw(i, "hidden") ?? "-").SequenceEqual(["-", "-", "-", "true", "true", "-", "true"]), "read marks hidden rows, also one without cells");
        var detailed = Items(tools.Read(path, ranges: [new("Tracker", "D4:E4")], format: "detailed").Result);
        Check(detailed[0].GetProperty("cell").GetProperty("RowHidden").GetBoolean() && !detailed[0].GetProperty("cell").TryGetProperty("FillColor", out _) && detailed[1].GetProperty("cell").GetProperty("FillColor").GetString() == "FFFF00", "detailed cells, absent ones included, carry RowHidden and FillColor only where they apply");
        Check(Raw(Items(tools.Inspect(path).Result)[0], "hiddenRows") == "3" && Raw(Items(tools.Inspect(path).Result)[1], "hiddenRows") is null, "inspect counts hidden rows");
        var hit = Items(tools.Search(path, "D-3").Result).EnumerateArray().Single(i => i.TryGetProperty("address", out _));
        Check(hit.GetProperty("cell").GetProperty("RowHidden").GetBoolean(), "search marks a match in a hidden row");

        JsonElement[] Find(string? key, string? fillColor = null, bool visibleOnly = false, string format = "table", ColumnFilter[]? filters = null)
            => Items(tools.FindRows(path, ["Tracker"], "Key", key, ["Status", "Owner"], format: format, filters: filters, fillColor: fillColor, visibleOnly: visibleOnly).Result).EnumerateArray().ToArray();
        static int[] Rows(JsonElement[] items) => items.Skip(1).Select(i => i.GetProperty("row").GetInt32()).ToArray();
        var yellow = Find(null, "#ffff00");
        Check(Rows(yellow).SequenceEqual([3, 4]) && yellow[0].GetProperty("status").GetString() == "rows_found" && yellow[0].GetProperty("fillColor").GetString() == "FFFF00"
            && Raw(yellow[1], "fillCells") == "[\"B3:D3\"]" && Raw(yellow[2], "fillCells") == "[\"E4\"]" && Raw(yellow[2], "hidden") == "true" && Raw(yellow[1], "fills") == "{\"Status\":\"FFFF00\",\"Owner\":\"FFFF00\"}",
            "find_rows finds rows by a fill in any column, says which cells have it, and marks hidden rows");
        var visible = Find(null, "FFFF00", true);
        Check(Rows(visible).SequenceEqual([3]) && visible[0].GetProperty("hiddenMatchesLeftOut").GetInt32() == 1 && Rows(Find(null, visibleOnly: true)).SequenceEqual([2, 3]) && Rows(Find(null)).SequenceEqual([2, 3, 4, 5]),
            "visibleOnly leaves hidden rows out and counts them; a null key lists every row with a value in the key column");
        Check(Rows(Find("D-3", "FFFF00")).SequenceEqual([4]) && Rows(Find("D-2", visibleOnly: true)).SequenceEqual([3]) && Rows(Find(null, "FFFF00", filters: [new("Status", "Closed")])).SequenceEqual([4]), "key, filters, fillColor and visibleOnly combine");
        var none = Find(null, "FFFF99");
        Check(none.Length == 1 && none[0].GetProperty("status").GetString() == "no_rows_found" && Raw(none[0], "fillColorsFound") == "{\"92D050\":2,\"FFFF00\":2,\"FFFFFF\":1}", "a fill no row has lists the fills there are");
        var hiddenKey = Find("D-3");
        Check(hiddenKey[0].GetProperty("status").GetString() == "unique_key" && Raw(hiddenKey[1], "hidden") == "true" && Raw(hiddenKey[1], "fillCells") is null, "an exact lookup marks a hidden row");
        Check(Raw(Find(null, "FFFF00", format: "compact")[1], "fillCells") == "[\"B3:D3\"]", "compact matches name the filled cells too");
        Error(tools.FindRows(path, ["Tracker"], "Key", null, ["Status"], fillColor: "yellow").Result, "invalid_input", "a colour name is refused");
        Error(tools.FindRows(path, ["Tracker"], "Key", null, ["Status"], keyMatch: "contains").Result, "invalid_input", "keyMatch without a key is refused");
        var first = Page(tools.FindRows(path, ["Tracker"], "Key", null, ["Status"], pageSize: 1, fillColor: "FFFF00").Result);
        Error(tools.FindRows(path, ["Tracker"], "Key", null, ["Status"], pageSize: 1, fillColor: "92D050", continuation: first.GetProperty("pagination").GetProperty("next").GetString()).Result, "invalid_cursor", "continuation binds fillColor");
        string csv = Path.Combine(directory, "fills.csv");
        File.WriteAllText(csv, "Key,Status\nD-1,Open\n");
        Error(tools.FindRows(csv, ["csv"], "Key", null, ["Status"], fillColor: "FFFF00").Result, "invalid_input", "a CSV file has no fills");
        Error(tools.FindRows(csv, ["csv"], "Key", null, ["Status"], visibleOnly: true).Result, "invalid_input", "a CSV file has no hidden rows");
        Check(Items(tools.FindRows(csv, ["csv"], "Key", null, ["Status"]).Result).GetArrayLength() == 2 && Hash(path) == before, "a null key works for CSV, and the workbook is unchanged");
        return new { fills = fills.Length };
    }
}
