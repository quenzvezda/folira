using System.Text.Json;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Review follow-ups: table ids, inherited styles, empty tables, rule ranges on append,
// sheet-name case and replaceable counts.
public static partial class ExcelEditingVerification
{
    static object ReviewChecks(string directory)
    {
        // Excel renames table parts on save but keeps ids: table1.xml id=2, table2.xml id=3.
        var saved = AppendWorkbook();
        saved["xl/tables/table1.xml"] = saved["xl/tables/table1.xml"].Replace("id=\"1\" name=\"Items\"", "id=\"2\" name=\"Items\"");
        saved["xl/tables/table2.xml"] = saved["xl/tables/table2.xml"].Replace("id=\"2\" name=\"WithTotals\"", "id=\"3\" name=\"WithTotals\"");
        string renumbered = Path.Combine(directory, "review-table-ids.xlsx");
        saved.Write(renumbered);
        var addTable = new WorkbookInput([new("Ledger", [], tables: [new("LedgerRows", "A2:C5")])]);
        string withTable = Accepted(renumbered, addTable, "a table is added to a workbook whose table part numbers and ids differ");
        var ids = PartsOf(withTable).Where(p => p.Key.StartsWith("xl/tables/", StringComparison.Ordinal)).ToDictionary(p => p.Key, p => (string?)Parse(p.Value).Root!.Attribute("id"));
        Check(ids["xl/tables/table3.xml"] == "4" && ids.Values.Distinct().Count() == ids.Count, "the new table part table3.xml gets id 4, one above the largest existing id, not its part number (3, taken by table2.xml)");
        var hidden = AppendWorkbook();
        hidden["xl/tables/table1.xml"] = hidden["xl/tables/table1.xml"].Replace("displayName=\"Items\"", "displayName=\"Shown\"");
        string displayed = Path.Combine(directory, "review-display-name.xlsx");
        hidden.Write(displayed);
        string? duplicate = null;
        try { PackageWriter.Workbook(displayed, Path.Combine(directory, "review-display-name-out.xlsx"), new([new("Ledger", [], tables: [new("shown", "A2:C5")])]), true); }
        catch (ArgumentException e) { duplicate = e.Message; }
        Check(duplicate?.Contains("Unique non-cell table name") == true, "a new table name equal to an existing displayName (any case) is refused");

        // New cells take the row's custom format, else the column's style.
        var styled = AppendWorkbook();
        styled["xl/worksheets/sheet1.xml"] = styled["xl/worksheets/sheet1.xml"].Replace("<sheetData>", "<cols><col min=\"4\" max=\"5\" width=\"12\" style=\"2\" customWidth=\"1\"/></cols><sheetData>")
            .Replace("</sheetData>", "<row r=\"9\" s=\"1\" customFormat=\"1\"><c r=\"C9\"/></row></sheetData>");
        string styledPath = Path.Combine(directory, "review-inherit.xlsx");
        styled.Write(styledPath);
        string edited = Accepted(styledPath, Edit("Ledger", C("E3", number: 5), C("A9", text: "row"), C("A12", number: 1), C("C9", number: 2)), "value-only edits on styled rows and columns are accepted");
        var cells = PartXml(edited, "xl/worksheets/sheet1.xml").Descendants(S + "c").ToDictionary(c => (string)c.Attribute("r")!, c => (string?)c.Attribute("s"));
        Check(cells["E3"] == "2" && cells["A9"] == "1" && cells["A12"] is null && cells["C9"] is null,
            "a new cell keeps its column style (E3) or its row's custom format (A9); unstyled places and existing cells are unchanged");
        Check(Cells(edited, "Ledger", "E3")["E3"].NumberFormat == "0.00", "the inherited column format reads back on the new cell");
        string appendedStyled = Path.Combine(directory, "review-inherit-append.xlsx");
        PackageWriter.AppendRows(styledPath, appendedStyled, "Ledger", [Record(new { Key = "K-4", Double = 3 })], null, "exact", true, default);
        var appendedCells = PartXml(appendedStyled, "xl/worksheets/sheet1.xml").Descendants(S + "c").ToDictionary(c => (string)c.Attribute("r")!, c => (string?)c.Attribute("s"));
        Check(appendedCells["D6"] == "2" && appendedCells["B6"] == "2" && appendedCells["A6"] is null,
            "append_rows takes the column style where the row above has no cell (D6) and still copies the cell above (B6)");

        // A header-only Excel table keeps one empty data row; the first record fills it.
        var empty = AppendWorkbook();
        empty["xl/worksheets/sheet2.xml"] = Xml($"<worksheet xmlns=\"{SNs}\" xmlns:r=\"{RNs}\"><dimension ref=\"A1:C2\"/><sheetData><row r=\"1\">{InlineCell("A1", "Code")}{InlineCell("B1", "Qty")}{InlineCell("C1", "Price")}</row><row r=\"2\"><c r=\"C2\" s=\"2\"/></row></sheetData>" +
            "<conditionalFormatting sqref=\"B2\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>3</formula></cfRule></conditionalFormatting><tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>");
        empty["xl/tables/table1.xml"] = empty["xl/tables/table1.xml"].Replace("A1:C4", "A1:C2");
        string emptyPath = Path.Combine(directory, "review-empty-table.xlsx");
        empty.Write(emptyPath);
        string emptyOut = Path.Combine(directory, "review-empty-table-out.xlsx");
        var (_, info) = PackageWriter.AppendRows(emptyPath, emptyOut, "Tbl", [Record(new { Code = "T1", Qty = 1, Price = 2.5 }), Record(new { Code = "T2" })], null, "exact", true, default);
        var table = PartXml(emptyOut, "xl/tables/table1.xml").Root!;
        var emptyCells = Cells(emptyOut, "Tbl", "A2:C3");
        Check(JsonSerializer.SerializeToElement(info).GetProperty("firstRow").GetInt32() == 2 && emptyCells["A2"].Value == "T1" && emptyCells["A3"].Value == "T2" &&
            (string?)table.Attribute("ref") == "A1:C3" && (string?)table.Element(S + "autoFilter")!.Attribute("ref") == "A1:C3" && emptyCells["C2"].NumberFormat == "0.00",
            "the first append to a header-only table fills its empty data row (A2) and the ref ends at A1:C3 without a blank row; the placeholder's style is kept");
        Check((string?)PartXml(emptyOut, "xl/worksheets/sheet2.xml").Root!.Element(S + "conditionalFormatting")!.Attribute("sqref") == "B2:B3",
            "a rule on the single empty data row grows with the table");

        // Rule ranges ending at the table's last row within its columns grow with the table.
        var rules = AppendWorkbook();
        rules["xl/worksheets/sheet2.xml"] = rules["xl/worksheets/sheet2.xml"].Replace("<tableParts",
            "<conditionalFormatting sqref=\"B2:B4 E2:E4 C4\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>3</formula></cfRule></conditionalFormatting>" +
            "<dataValidations count=\"2\"><dataValidation type=\"whole\" sqref=\"A2:A4\"><formula1>0</formula1></dataValidation><dataValidation type=\"whole\" sqref=\"B2:B3\"><formula1>0</formula1></dataValidation></dataValidations><tableParts");
        string rulesPath = Path.Combine(directory, "review-table-rules.xlsx");
        rules.Write(rulesPath);
        string rulesOut = Path.Combine(directory, "review-table-rules-out.xlsx");
        var (notes, _) = PackageWriter.AppendRows(rulesPath, rulesOut, "Tbl", [Record(new { Code = "T5" }), Record(new { Code = "T6" })], null, "exact", true, default);
        var sheet2 = PartXml(rulesOut, "xl/worksheets/sheet2.xml").Root!;
        Check((string?)sheet2.Element(S + "conditionalFormatting")!.Attribute("sqref") == "B2:B6 E2:E4 C4" &&
            sheet2.Descendants(S + "dataValidation").Select(v => (string?)v.Attribute("sqref")).SequenceEqual(["A2:A6", "B2:B3"]),
            "conditional formatting and validation ranges ending at the table's last row inside its columns are extended; ranges outside it, ending earlier or on the last row only are not");
        Check(notes.Any(n => n.Contains("now end at row 6") && n.Contains("2 conditional formatting") && n.Contains("chart series")),
            "the append note states the extended ranges and that chart series, names and fixed formulas keep their last row");
        string plainOut = Path.Combine(directory, "review-plain-append.xlsx");
        var (plainNotes, _) = PackageWriter.AppendRows(Path.Combine(directory, "append.xlsx"), plainOut, "Ledger", [Record(new { Key = "K-4" })], null, "exact", true, default);
        Check(plainNotes.Any(n => n.StartsWith("No range was extended", StringComparison.Ordinal)), "appending below a plain header block says no range was extended");

        // Sheet names are case-insensitive in Excel: a case variant must not add a duplicate.
        string variantOut = Path.Combine(directory, "review-sheet-case.xlsx");
        string? message = null;
        try { PackageWriter.Workbook(Path.Combine(directory, "append.xlsx"), variantOut, new([new("ledger", [C("A1", text: "x")])]), false); }
        catch (FoliraException e) when (e.Code == "unsupported_edit") { message = e.Message; }
        Check(message?.Contains("differs only by case") == true && !File.Exists(variantOut), "a template sheet name differing only by case is refused instead of creating a duplicate sheet");

        // search_values replaceableCount equals the count replace_values expects.
        string formulas = Path.Combine(directory, "review-replaceable.xlsx");
        var parts = RichWorkbook(true);
        parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].Replace("</row><row r=\"3\"", "<c r=\"K2\" t=\"str\"><f>\"Op\"&amp;\"en\"</f><v>Open</v></c></row><row r=\"3\"");
        parts.Write(formulas);
        JsonElement[] summaries;
        using (var reader = new WorkbookReader(formulas))
            summaries = reader.SearchValues(null, "Open", "exact", null, 0, 16, 500, default).Select(i => JsonSerializer.SerializeToElement(i)).Where(i => i.TryGetProperty("summary", out _)).ToArray();
        int matched = summaries.Sum(s => s.GetProperty("matchCount").GetInt32()), replaceable = summaries.Sum(s => s.GetProperty("replaceableCount").GetInt32());
        var (_, report) = PackageWriter.ReplaceValues(formulas, Path.Combine(directory, "review-replaceable-out.xlsx"), "Open", "Pending", replaceable, "exact", null, null, default);
        Check(matched == 3 && replaceable == 2 && JsonSerializer.SerializeToElement(report).GetProperty("replaced").GetInt32() == 2,
            "search_values replaceableCount (2) excludes the matching formula cache counted by matchCount (3) and is accepted by replace_values as expectedCount");
        return new { newTableId = 4, inheritedStyles = 3, emptyTableRef = "A1:C3", extendedRules = 2, replaceable };
    }
}
