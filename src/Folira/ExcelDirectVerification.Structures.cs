using System.Text.Json;
using static Folira.ReadingPackage;

namespace Folira;

public static partial class ExcelDirectVerification
{
    const string TableType = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

    // Goal 3: bounded structure listings behind detail=structures; default unchanged.
    static object StructureChecks(string directory, Tools tools)
    {
        string path = Path.Combine(directory, "structures.xlsx");
        string x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", xm = "http://schemas.microsoft.com/office/excel/2006/main";
        string longSqref = string.Join(" ", Enumerable.Range(1, 600).Select(i => "G" + i * 2));
        string longReference = "Lists!$A$1+" + string.Join("+", Enumerable.Repeat("1", 1045));
        string merges = string.Concat(Enumerable.Range(1, 5).Select(i => $"<mergeCell ref='H{i}:I{i}'/>"));
        string data = Sheet(TextRow(1, "Key", "Choice", "Score", "Pick") + TextRow(2, "CASE-001", "Yes", "", ""),
            $"<mergeCells count='5'>{merges}</mergeCells>" +
            "<dataValidations count='2'>" +
            "<dataValidation type='list' allowBlank='1' showDropDown='1' sqref='B2:B10'><formula1>\"Yes,No\"</formula1></dataValidation>" +
            $"<dataValidation type='whole' operator='between' sqref='{longSqref}'><formula1>1</formula1><formula2>10</formula2></dataValidation>" +
            "</dataValidations>" +
            "<tableParts count='3'><tablePart r:id='t1'/><tablePart r:id='t2'/><tablePart r:id='t3'/></tableParts>" +
            $"<extLst><ext uri='{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}' xmlns:x14='{x14}'><x14:dataValidations count='1' xmlns:xm='{xm}'>" +
            "<x14:dataValidation type='list' allowBlank='1'><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>D2:D10</xm:sqref></x14:dataValidation>" +
            "</x14:dataValidations></ext></extLst>");
        string tableRelationships =
            $"<Relationship Id='t1' Type='{R}/table' Target='../tables/table1.xml'/>" +
            $"<Relationship Id='t2' Type='{R}/table' Target='../tables/table2.xml'/>" +
            $"<Relationship Id='t3' Type='{R}/table' Target='../tables/missing.xml'/>";
        string names = "<definedNames>" +
            "<definedName name='Rate'>Lists!$B$1</definedName>" +
            "<definedName name='LocalRange' localSheetId='0'>Data!$A$1:$B$2</definedName>" +
            "<definedName name='_xlnm.Print_Area' localSheetId='1' hidden='1'>Lists!$A$1:$C$3</definedName>" +
            "<definedName name='BadScope' localSheetId='7'>1</definedName>" +
            $"<definedName name='LongName'>{longReference}</definedName>" +
            "</definedNames>";
        Package(path,
        [
            new("Data", data, tableRelationships),
            new("Lists", Sheet(TextRow(1, "Yes") + TextRow(2, "No")))
        ], names, new()
        {
            ["xl/tables/table1.xml"] = ($"<table xmlns='{S}' id='1' name='Items' displayName='Items' ref='A1:C4'><autoFilter ref='A1:C4'/><tableColumns count='3'><tableColumn id='1' name='Key'/><tableColumn id='2' name='Choice'/><tableColumn id='3' name='Score'/></tableColumns></table>", TableType),
            ["xl/tables/table2.xml"] = ($"<table xmlns='{S}' id='2' name='Bare' displayName='Bare' ref='E1:F3' headerRowCount='0' totalsRowCount='1'><tableColumns count='2'><tableColumn id='1' name='Column1'/><tableColumn id='2' name='Column2'/></tableColumns></table>", TableType)
        });
        string before = Hash(path);

        var summary = Items(tools.InspectWorkbook(path));
        string legacy;
        using (var reader = new WorkbookReader(path))
            legacy = JsonSerializer.Serialize(reader.Inspect(default).ToArray());
        Check(JsonSerializer.Serialize(summary) == legacy && summary.EnumerateArray().All(i => !i.TryGetProperty("structure", out _)),
            "default inspect_workbook items are unchanged and carry no structure listings");

        var capped = Items(tools.InspectWorkbook(path, detail: "structures", maxStructureItems: 3)).EnumerateArray().ToArray();
        string Kind(JsonElement item) => item.TryGetProperty("structure", out var s) ? s.GetString()! : "sheet:" + item.GetProperty("sheet").GetString();
        Check(capped.Select(Kind).SequenceEqual(["definedNames", "definedName", "definedName", "definedName", "sheet:Data", "summary", "table", "table", "table", "mergedArea", "mergedArea", "mergedArea", "dataValidation", "dataValidation", "dataValidation", "sheet:Lists", "summary"]),
            "structures detail orders defined names, then each sheet item with its summary and listings");
        var namesSummary = capped[0];
        Check(namesSummary.GetProperty("count").GetInt32() == 5 && namesSummary.GetProperty("listed").GetInt32() == 3 && namesSummary.GetProperty("truncated").GetBoolean(),
            "defined names keep a complete count with explicit truncation");
        var dataSummary = capped[5];
        Check(dataSummary.GetProperty("mergedAreas").GetProperty("count").GetInt32() == 5 && dataSummary.GetProperty("mergedAreas").GetProperty("listed").GetInt32() == 3 && dataSummary.GetProperty("mergedAreas").GetProperty("truncated").GetBoolean() &&
            dataSummary.GetProperty("dataValidations").GetProperty("count").GetInt32() == 3 && dataSummary.GetProperty("dataValidations").GetProperty("worksheet").GetInt32() == 2 &&
            dataSummary.GetProperty("dataValidations").GetProperty("x14Extension").GetInt32() == 1 && !dataSummary.GetProperty("dataValidations").GetProperty("truncated").GetBoolean() &&
            dataSummary.GetProperty("tables").GetProperty("count").GetInt32() == 3, "per-sheet summary counts merged areas, worksheet/x14 validations and tables completely");
        Check(capped[16].GetProperty("mergedAreas").GetProperty("count").GetInt32() == 0 && capped[16].GetProperty("tables").GetProperty("count").GetInt32() == 0, "a sheet without structures reports zero counts");
        var boundary = Items(tools.InspectWorkbook(path, detail: "structures", maxStructureItems: 5)).EnumerateArray().First(i => i.TryGetProperty("mergedAreas", out _));
        Check(!boundary.GetProperty("mergedAreas").GetProperty("truncated").GetBoolean() && boundary.GetProperty("mergedAreas").GetProperty("listed").GetInt32() == 5, "maxStructureItems equal to the count is not truncated");

        var full = Items(tools.InspectWorkbook(path, detail: "structures")).EnumerateArray().ToArray();
        JsonElement Name(string name) => full.Single(i => Kind(i) == "definedName" && i.GetProperty("name").GetString() == name);
        Check(Name("Rate").GetProperty("scope").GetString() == "workbook" && Name("Rate").GetProperty("reference").GetString() == "Lists!$B$1" && !Name("Rate").GetProperty("hidden").GetBoolean(),
            "workbook-scoped defined name with its stored reference");
        Check(Name("LocalRange").GetProperty("scope").GetString() == "Data" && Name("LocalRange").GetProperty("localSheetId").GetInt32() == 0, "sheet-scoped name resolves localSheetId to the sheet name");
        Check(Name("_xlnm.Print_Area").GetProperty("builtIn").GetBoolean() && Name("_xlnm.Print_Area").GetProperty("hidden").GetBoolean() && Name("_xlnm.Print_Area").GetProperty("scope").GetString() == "Lists",
            "built-in hidden print area reported with scope");
        Check(Name("BadScope").GetProperty("scope").ValueKind == JsonValueKind.Null && Name("BadScope").TryGetProperty("scopeStatus", out _), "out-of-range localSheetId is explicit, not guessed");
        Check(Name("LongName").GetProperty("referenceTruncated").GetBoolean() && Name("LongName").GetProperty("referenceLength").GetInt32() == longReference.Length && Name("LongName").GetProperty("reference").GetString()!.Length == 2000,
            "long defined-name reference shortened explicitly with its length");
        var tables = full.Where(i => Kind(i) == "table").ToArray();
        Check(tables[0].GetProperty("name").GetString() == "Items" && tables[0].GetProperty("ref").GetString() == "A1:C4" && tables[0].GetProperty("headerRow").GetBoolean() &&
            !tables[0].GetProperty("totalsRow").GetBoolean() && tables[0].GetProperty("columnCount").GetInt32() == 3 && tables[0].GetProperty("locator").GetString() == "xl/tables/table1.xml",
            "table with header row reported with name, range and columns");
        Check(!tables[1].GetProperty("headerRow").GetBoolean() && tables[1].GetProperty("totalsRow").GetBoolean(), "headerless table with totals row reported as such");
        Check(!tables[2].GetProperty("supported").GetBoolean(), "missing table part reported as unsupported instead of failing inspection");
        var validations = full.Where(i => Kind(i) == "dataValidation").ToArray();
        Check(validations[0].GetProperty("type").GetString() == "list" && validations[0].GetProperty("formula1").GetString() == "\"Yes,No\"" && validations[0].GetProperty("sqref").GetString() == "B2:B10" &&
            validations[0].GetProperty("showDropDownAttribute").GetString() == "1" && validations[0].GetProperty("allowBlank").GetBoolean(), "list validation reported with stored formula and raw showDropDown");
        Check(validations[1].GetProperty("operator").GetString() == "between" && validations[1].GetProperty("formula2").GetString() == "10" && validations[1].GetProperty("sqrefTruncated").GetBoolean() &&
            validations[1].GetProperty("sqrefLength").GetInt32() == longSqref.Length, "whole-number validation keeps both formulas and shortens a long sqref explicitly");
        Check(validations[2].GetProperty("source").GetString() == "x14 extension" && validations[2].GetProperty("formula1").GetString() == "Lists!$A$1:$A$3" && validations[2].GetProperty("sqref").GetString() == "D2:D10",
            "x14 extension validation reported with its cross-sheet list source");
        Check(full.Where(i => Kind(i) == "mergedArea").Select(i => i.GetProperty("ref").GetString()).SequenceEqual(["H1:I1", "H2:I2", "H3:I3", "H4:I4", "H5:I5"]), "merged areas listed in stored order");

        var collected = new List<JsonElement>();
        string? cursor = null;
        do
        {
            var page = Page(tools.InspectWorkbook(path, pageSize: 4, continuation: cursor, detail: "structures"));
            collected.AddRange(page.GetProperty("items").EnumerateArray());
            cursor = Next(page);
        } while (cursor is not null);
        Check(JsonSerializer.Serialize(collected) == JsonSerializer.Serialize(full), "paged structure listings reproduce the unpaged sequence");
        string firstCursor = Next(Page(tools.InspectWorkbook(path, pageSize: 4, detail: "structures")))!;
        Error(tools.InspectWorkbook(path, pageSize: 4, continuation: firstCursor), "invalid_cursor", "inspect continuation binds detail");
        Error(tools.InspectWorkbook(path, detail: "everything"), "invalid_input", "unknown detail refused");
        Error(tools.InspectWorkbook(path, detail: "structures", maxStructureItems: 0), "invalid_input", "maxStructureItems lower bound");
        Error(tools.InspectWorkbook(path, detail: "structures", maxStructureItems: 1001), "invalid_input", "maxStructureItems upper bound");

        // The rich reading fixture has a chartsheet: unsupported sheets stay first.
        string richRoot = Path.Combine(directory, "structures-rich");
        ReadingFixtures.Create(richRoot);
        var rich = Items(tools.InspectWorkbook(Path.Combine(richRoot, "synthetic.xlsx"), detail: "structures")).EnumerateArray().ToArray();
        Check(rich[0].GetProperty("sheet").GetString() == "Chart" && !rich[0].GetProperty("supported").GetBoolean() && Kind(rich[1]) == "definedNames" && rich[1].GetProperty("count").GetInt32() == 0 &&
            Kind(rich[2]) == "sheet:Data" && rich[3].GetProperty("mergedAreas").GetProperty("count").GetInt32() == 1 && rich[4].GetProperty("ref").GetString() == "K1:L1",
            "unsupported sheets precede defined names; merged area previously only flagged is now listed");
        Check(Hash(path) == before, "structure inspection leaves the source unchanged");
        return new { categories = new[] { "definedNames", "tables", "mergedAreas", "dataValidations (worksheet and x14)" }, defaultMaxStructureItems = 200, maxStructureItems = 1000, textClip = 2000 };
    }
}
