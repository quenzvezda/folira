using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Goal 3: append_rows.
public static partial class ExcelEditingVerification
{
    static string InlineCell(string address, string text, int? style = null)
        => $"<c r=\"{address}\"{(style is null ? "" : $" s=\"{style}\"")} t=\"inlineStr\"><is><t>{System.Security.SecurityElement.Escape(text)}</t></is></c>";

    // Ledger: title in row 1, headers in row 2, data rows 3..5 with styled amounts and an
    // optional Double formula column (shared fill-down or plain). Tbl: a table without
    // totals. Totals: a table with a totals row. Twice: two rows with the same headers.
    internal static Parts AppendWorkbook(string formulas = "none")
    {
        var parts = new Parts();
        parts.Defaults.Add(("rels", "application/vnd.openxmlformats-package.relationships+xml"));
        parts.Defaults.Add(("xml", "application/xml"));
        parts.Add("_rels/.rels", Rels(Rel("rId1", "officeDocument", "xl/workbook.xml")), null);
        string[] sheets = ["Ledger", "Tbl", "Totals", "Twice"];
        parts.Add("xl/workbook.xml", Xml($"<workbook xmlns=\"{SNs}\" xmlns:r=\"{RNs}\"><sheets>" + string.Concat(sheets.Select((s, i) => $"<sheet name=\"{s}\" sheetId=\"{i + 1}\" r:id=\"rId{i + 1}\"/>")) + "</sheets></workbook>"),
            Type + "spreadsheetml.sheet.main+xml");
        parts.Add("xl/_rels/workbook.xml.rels", Rels([.. sheets.Select((_, i) => Rel("rId" + (i + 1), "worksheet", $"worksheets/sheet{i + 1}.xml")), Rel("rId9", "styles", "styles.xml")]), null);
        parts.Add("xl/styles.xml", Xml($"<styleSheet xmlns=\"{SNs}\"><numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"0.00\"/></numFmts>" +
            "<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
            "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
            "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
            "<cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs>" +
            "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"), Type + "spreadsheetml.styles+xml");
        string Worksheet(string rows, string after = "") => Xml($"<worksheet xmlns=\"{SNs}\" xmlns:r=\"{RNs}\"><dimension ref=\"A1\"/><sheetData>{rows}</sheetData>{after}</worksheet>");
        var ledger = new StringBuilder($"<row r=\"1\">{InlineCell("A1", "Ledger report", 1)}</row><row r=\"2\" spans=\"1:4\">{InlineCell("A2", "Key", 1)}{InlineCell("B2", "Amount", 1)}{InlineCell("C2", "Status", 1)}{InlineCell("D2", "Double", 1)}</row>");
        for (int r = 3; r <= 5; r++)
        {
            string formula = formulas switch
            {
                "shared" => r == 3 ? FormulaCell("D3", "t=\"shared\" ref=\"D3:D5\" si=\"0\"", "B3*2", 20) : $"<c r=\"D{r}\" s=\"2\"><f t=\"shared\" si=\"0\"/><v>{20 * (r - 2)}</v></c>",
                "normal" => FormulaCell("D" + r, null, $"B{r}*2", 20 * (r - 2)),
                "whole-column" => FormulaCell("D" + r, null, "SUM(B:B)", 60),
                _ => ""
            };
            ledger.Append($"<row r=\"{r}\" spans=\"1:4\">{InlineCell("A" + r, "K-" + (r - 2))}{NumberCell("B" + r, 10 * (r - 2), 2)}{InlineCell("C" + r, "Open")}{formula}</row>");
        }
        parts.Add("xl/worksheets/sheet1.xml", Worksheet(ledger.ToString().Replace("<c r=\"D3\">", "<c r=\"D3\" s=\"2\">")), Type + "spreadsheetml.worksheet+xml");
        string Table(int id, string name, string reference, int totals) => Xml($"<table xmlns=\"{SNs}\" id=\"{id}\" name=\"{name}\" displayName=\"{name}\" ref=\"{reference}\"{(totals > 0 ? " totalsRowCount=\"1\"" : "")}><autoFilter ref=\"{(totals > 0 ? "A1:C3" : reference)}\"/><tableColumns count=\"3\"><tableColumn id=\"1\" name=\"Code\"{(totals > 0 ? " totalsRowLabel=\"Total\"" : "")}/><tableColumn id=\"2\" name=\"Qty\"/><tableColumn id=\"3\" name=\"Price\"/></tableColumns><tableStyleInfo name=\"TableStyleMedium2\" showRowStripes=\"1\"/></table>");
        string TableRows(int last) => $"<row r=\"1\">{InlineCell("A1", "Code")}{InlineCell("B1", "Qty")}{InlineCell("C1", "Price")}</row>" +
            string.Concat(Enumerable.Range(2, last - 1).Select(r => $"<row r=\"{r}\">{InlineCell("A" + r, "T" + r)}{NumberCell("B" + r, r)}{NumberCell("C" + r, r * 1.5, 2)}</row>"));
        parts.Add("xl/worksheets/sheet2.xml", Worksheet(TableRows(4), "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>"), Type + "spreadsheetml.worksheet+xml");
        parts.Add("xl/worksheets/_rels/sheet2.xml.rels", Rels(Rel("rId1", "table", "../tables/table1.xml")), null);
        parts.Add("xl/tables/table1.xml", Table(1, "Items", "A1:C4", 0), Type + "spreadsheetml.table+xml");
        parts.Add("xl/worksheets/sheet3.xml", Worksheet(TableRows(3) + $"<row r=\"4\">{InlineCell("A4", "Total")}</row>", "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>"), Type + "spreadsheetml.worksheet+xml");
        parts.Add("xl/worksheets/_rels/sheet3.xml.rels", Rels(Rel("rId1", "table", "../tables/table2.xml")), null);
        parts.Add("xl/tables/table2.xml", Table(2, "WithTotals", "A1:C4", 1), Type + "spreadsheetml.table+xml");
        parts.Add("xl/worksheets/sheet4.xml", Worksheet($"<row r=\"1\">{InlineCell("A1", "Key")}{InlineCell("B1", "Amount")}</row><row r=\"2\">{InlineCell("A2", "x")}</row><row r=\"5\">{InlineCell("A5", "Key")}{InlineCell("B5", "Amount")}</row>"), Type + "spreadsheetml.worksheet+xml");
        return parts;
    }

    static Dictionary<string, JsonElement> Record(object value) => JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(JsonSerializer.Serialize(value))!;

    static async Task<object> AppendRowsChecks(string directory, Tools tools)
    {
        string source = Path.Combine(directory, "append.xlsx");
        AppendWorkbook().Write(source);
        string output = Path.Combine(directory, "append-out.xlsx");
        var result = Data(await tools.AppendRows(source, output, Revision(source), "Ledger",
            [Record(new { Key = "K-4", Amount = 40, Status = "Closed" }), Record(new { Key = "K-5", Amount = 50.5 })]));
        var appended = result.GetProperty("appended");
        Check(appended.GetProperty("headerRow").GetInt32() == 2 && appended.GetProperty("firstRow").GetInt32() == 6 && appended.GetProperty("lastRow").GetInt32() == 7 && appended.GetProperty("table").ValueKind == JsonValueKind.Null,
            "append_rows detects header row 2 below a title and appends after the last used row (rows 6..7)");
        var cells = Cells(output, "Ledger", "A6:D7");
        Check(cells["A6"].Value == "K-4" && cells["B6"].Value == "40" && cells["C6"].Value == "Closed" && cells["B7"].Value == "50.5" && !cells.ContainsKey("C7"),
            "record values land under their headers; omitted headers stay blank");
        Check(cells["B6"].NumberFormat == "0.00" && cells["B7"].NumberFormat == "0.00", "the previous row's cell styles and number formats are copied");
        Check(ChangedParts(source, output).SequenceEqual(["xl/worksheets/sheet1.xml"]), "only the target worksheet changes");

        string table = Path.Combine(directory, "append-table.xlsx");
        result = Data(await tools.AppendRows(source, table, Revision(source), "Tbl", [Record(new { code = "T5", qty = 5, price = 7.5 }), Record(new { CODE = "T6" })], headerMatch: "caseInsensitive"));
        var tableXml = PartXml(table, "xl/tables/table1.xml").Root!;
        Check(result.GetProperty("appended").GetProperty("table").GetString() == "Items" && (string?)tableXml.Attribute("ref") == "A1:C6" && (string?)tableXml.Element(S + "autoFilter")!.Attribute("ref") == "A1:C6",
            "appending below an Excel table extends the table ref and its autofilter (caseInsensitive headers)");
        Check(Cells(table, "Tbl", "A5:C6")["C5"].Value == "7.5" && Cells(table, "Tbl", "C5")["C5"].NumberFormat == "0.00", "table rows are written with the previous row's formats");

        async Task Refused(string name, string sheet, Dictionary<string, JsonElement>[] records, string code, string label, string? contains = null, string headerMatch = "exact", int? headerRow = null, string? file = null)
        {
            string target = Path.Combine(directory, "append-refused-" + name + ".xlsx");
            string input = file ?? source;
            var error = Error(await tools.AppendRows(input, target, Revision(input), sheet, records, headerRow, headerMatch), code, label);
            Check(!File.Exists(target) && (contains is null || error.GetProperty("error").GetProperty("message").GetString()!.Contains(contains)), label + " publishes nothing" + (contains is null ? "" : " and names " + contains));
        }
        await Refused("unknown", "Ledger", [Record(new { Key = "K-9", Amout = 1 })], "unknown_header", "an unknown header name is an error", "Valid headers: 'Key', 'Amount', 'Status', 'Double'");
        await Refused("ambiguous", "Twice", [Record(new { Key = "x" })], "ambiguous_header", "two header rows with every requested header are ambiguous, never guessed");
        Data(await tools.AppendRows(source, Path.Combine(directory, "append-twice.xlsx"), Revision(source), "Twice", [Record(new { Key = "y" })], headerRow: 5));
        Check(Cells(Path.Combine(directory, "append-twice.xlsx"), "Twice", "A6")["A6"].Value == "y", "an explicit headerRow resolves that ambiguity");
        await Refused("not-found", "Tbl", [Record(new { Nothing = "x" })], "header_not_found", "a header found nowhere is header_not_found");
        await Refused("totals", "Totals", [Record(new { Code = "x" })], "unsupported_edit", "appending to a table with a totals row is refused", "totals row");
        await Refused("loose", "Ledger", [Record(new { key = "x" })], "header_not_found", "exact header matching is the default");
        string blocked = Path.Combine(directory, "append-blocked.xlsx");
        var blockedParts = AppendWorkbook();
        blockedParts["xl/worksheets/sheet1.xml"] = blockedParts["xl/worksheets/sheet1.xml"].Replace("</sheetData>", $"<row r=\"8\">{InlineCell("B8", "note below")}</row></sheetData>");
        blockedParts.Write(blocked);
        await Refused("collision", "Ledger", [Record(new { Key = "a" }), Record(new { Key = "b" }), Record(new { Key = "c" })], "rows_not_empty", "rows that would overwrite values below the block are refused", "Row 8", file: blocked);
        Error(await tools.AppendRows(source, Path.Combine(directory, "append-bad-value.xlsx"), Revision(source), "Ledger", [Record(new { Key = new[] { 1, 2 } })]), "invalid_input", "array record values are refused");
        Error(await tools.AppendRows(source, Path.Combine(directory, "append-too-many.xlsx"), Revision(source), "Ledger", Enumerable.Range(0, 1001).Select(i => Record(new { Key = "k" })).ToArray()), "invalid_input", "more than 1000 records are refused");
        Error(await tools.AppendRows(source, Path.Combine(directory, "append-duplicate.xlsx"), Revision(source), "Ledger", [Record(new Dictionary<string, object> { ["Key"] = "a", ["key"] = "b" })], headerMatch: "caseInsensitive"), "invalid_input", "a record naming one header twice under loose matching is refused");

        // Formula fill-down, checked on the transformed package (recalculation needs Office).
        string shared = Path.Combine(directory, "append-shared.xlsx");
        AppendWorkbook("shared").Write(shared);
        string filled = Path.Combine(directory, "append-shared-out.xlsx");
        var (notes, info) = PackageWriter.AppendRows(shared, filled, "Ledger", [Record(new { Key = "K-4", Amount = 40 }), Record(new { Key = "K-5", Amount = 50 })], null, "exact", true, default);
        var formulas = PartXml(filled, "xl/worksheets/sheet1.xml").Descendants(S + "c").Where(c => ((string?)c.Attribute("r"))?.StartsWith('D') == true).ToDictionary(c => (string)c.Attribute("r")!);
        Check(formulas["D6"].Element(S + "f")!.Value == "B6*2" && formulas["D7"].Element(S + "f")!.Value == "B7*2" && (string?)formulas["D6"].Attribute("s") == "2" &&
            !formulas["D6"].Element(S + "f")!.HasAttributes && XNode.DeepEquals(formulas["D3"], PartXml(shared, "xl/worksheets/sheet1.xml").Descendants(S + "c").Single(c => (string?)c.Attribute("r") == "D3")),
            "a shared fill-down column is continued with translated plain formulas (B6*2, B7*2); the shared group is untouched");
        Check(JsonSerializer.SerializeToElement(info).GetProperty("filledFormulas")[0].GetProperty("firstRowFormula").GetString() == "B6*2", "the result reports the filled formula column");
        string declined = Path.Combine(directory, "append-whole-column.xlsx");
        AppendWorkbook("whole-column").Write(declined);
        await Refused("declined", "Ledger", [Record(new { Key = "x" })], "formula_fill_declined", "a formula the translator declines is never guessed", "cannot be filled down", file: declined);
        string noFill = Path.Combine(directory, "append-no-fill.xlsx");
        PackageWriter.AppendRows(declined, noFill, "Ledger", [Record(new { Key = "x" })], null, "exact", false, default);
        Check(!Cells(noFill, "Ledger", "D6").ContainsKey("D6") || Cells(noFill, "Ledger", "D6")["D6"].FormulaType is null, "fillFormulas=false leaves formula columns without a value");
        string published = Path.Combine(directory, "append-shared-published.xlsx");
        Error(await tools.AppendRows(shared, published, Revision(shared), "Ledger", [Record(new { Key = "x", Amount = 1 })]), "backend_unavailable", "formula-bearing appends require native recalculation");
        Check(!File.Exists(published), "nothing is published without recalculation");
        return new { appendedRows = 2, tableRef = "A1:C6", notes };
    }

    // Goal 4: replace_values.
    static async Task<object> ReplaceValuesChecks(string directory, Tools tools)
    {
        string source = Path.Combine(directory, "replace.xlsx");
        RichWorkbook(false).Write(source);
        string output = Path.Combine(directory, "replace-out.xlsx");
        var result = Data(await tools.ReplaceValues(source, output, Revision(source), "Open", "Pending", 2));
        var report = result.GetProperty("replacement");
        var cells = Cells(output, "Data", "E2:E6");
        Check(report.GetProperty("replaced").GetInt32() == 2 && cells["E3"].Value == "Pending" && cells["E5"].Value == "Pending" && cells["E2"].Value == "Closed",
            "replace_values replaces the exact matches across all sheets when expectedCount agrees");
        Check(report.GetProperty("replacements").EnumerateArray().Select(r => r.GetProperty("address").GetString() + ":" + r.GetProperty("before").GetString() + ">" + r.GetProperty("after").GetString()).SequenceEqual(["E3:Open>Pending", "E5:Open>Pending"]),
            "each replacement is reported with sheet, address, before and after");
        Check(ChangedParts(source, output).SequenceEqual(["xl/sharedStrings.xml", "xl/worksheets/sheet1.xml"]) &&
            (int)PartXml(output, "xl/sharedStrings.xml").Root!.Attribute("count")! == (int)PartXml(source, "xl/sharedStrings.xml").Root!.Attribute("count")! - 2,
            "replacements use the edit_workbook pipeline: only the worksheet and the shared-string count change");

        string mismatch = Path.Combine(directory, "replace-mismatch.xlsx");
        var error = Error(await tools.ReplaceValues(source, mismatch, Revision(source), "Open", "Pending", 3), "count_mismatch", "a different number of matches than expectedCount writes nothing");
        Check(!File.Exists(mismatch) && error.GetProperty("error").GetProperty("message").GetString()!.Contains("Data!E3; Data!E5"), "the mismatch names the actual matches");

        string contains = Path.Combine(directory, "replace-contains.xlsx");
        report = Data(await tools.ReplaceValues(source, contains, Revision(source), "item-", "ID-", 5, match: "containsCaseInsensitive", sheets: ["Data"])).GetProperty("replacement");
        Check(Cells(contains, "Data", "A2")["A2"].Value == "ID-1" && Cells(contains, "Data", "A6")["A6"].Value == "ID-5" && report.GetProperty("matching").GetString()!.Contains("every occurrence"),
            "containsCaseInsensitive replaces every occurrence inside matching values");
        string ranged = Path.Combine(directory, "replace-ranged.xlsx");
        Data(await tools.ReplaceValues(source, ranged, Revision(source), "ITEM", "ROW", 2, match: "contains", ranges: [new("Data", "A2:A3")]));
        Check(Cells(ranged, "Data", "A2:A4")["A3"].Value == "ROW-2" && Cells(ranged, "Data", "A4")["A4"].Value == "ITEM-3", "ranges limit replacements to the selected cells");
        string trimmed = Path.Combine(directory, "replace-trimmed.xlsx");
        Data(await tools.ReplaceValues(source, trimmed, Revision(source), " closed ", "Done", 3, match: "trimmedCaseInsensitive"));
        Check(Cells(trimmed, "Data", "E2")["E2"].Value == "Done", "whole-value modes replace the entire cell value");

        Error(await tools.ReplaceValues(source, Path.Combine(directory, "replace-rich.xlsx"), Revision(source), "Merged", "Joined", 1), "unsupported_edit", "rich-text cells are refused rather than flattened");
        Error(await tools.ReplaceValues(source, Path.Combine(directory, "replace-header.xlsx"), Revision(source), "Code", "Id", 1), "unsupported_edit", "a table header match is refused (column renaming)");
        Error(await tools.ReplaceValues(source, Path.Combine(directory, "replace-empty.xlsx"), Revision(source), "", "x", 1), "invalid_input", "an empty find is refused");
        Error(await tools.ReplaceValues(source, Path.Combine(directory, "replace-both.xlsx"), Revision(source), "Open", "x", 2, sheets: ["Data"], ranges: [new("Data", "A1:B2")]), "invalid_input", "sheets and ranges together are refused");
        Error(await tools.ReplaceValues(source, Path.Combine(directory, "replace-sheet.xlsx"), Revision(source), "Open", "x", 2, sheets: ["Missing"]), "sheet_not_found", "an unknown sheet is refused");

        // Formula caches are never replaced; checked on the transformed package.
        string formulas = Path.Combine(directory, "replace-formulas.xlsx");
        var parts = RichWorkbook(true);
        parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].Replace("</row><row r=\"3\"", "<c r=\"K2\" t=\"str\"><f>\"Op\"&amp;\"en\"</f><v>Open</v></c></row><row r=\"3\"");
        parts.Write(formulas);
        var (_, direct) = PackageWriter.ReplaceValues(formulas, Path.Combine(directory, "replace-formulas-out.xlsx"), "Open", "Pending", 2, "exact", null, null, default);
        var directReport = JsonSerializer.SerializeToElement(direct);
        var k2 = Cells(Path.Combine(directory, "replace-formulas-out.xlsx"), "Data", "K2")["K2"];
        Check(directReport.GetProperty("formulaCachesNotReplaced").GetInt32() == 1 && k2.Formula == "\"Op\"&\"en\"" && k2.Value == "Open",
            "a formula whose cached text matches is never replaced and is reported separately");
        Error(await tools.ReplaceValues(formulas, Path.Combine(directory, "replace-formulas-published.xlsx"), Revision(formulas), "Open", "Pending", 2), "backend_unavailable", "replacements in formula-bearing workbooks require native recalculation");
        return new { exact = 2, contains = 5, mismatchRefused = true };
    }
}
