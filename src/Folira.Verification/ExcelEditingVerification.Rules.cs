using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Goal 5: data validations, conditional formats and hyperlinks written by edit_workbook
// and create_workbook.
public static partial class ExcelEditingVerification
{
    static SheetInput Rules(string sheet, CellInput[] cells, ValidationInput[]? validations = null, ConditionalFormatInput[]? formats = null, HyperlinkInput[]? hyperlinks = null)
        => new(sheet, cells, validations: validations, conditionalFormats: formats, hyperlinks: hyperlinks);

    static bool InSchemaOrder(XElement worksheet)
    {
        string[] order = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetProtection", "autoFilter", "mergeCells", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "drawing", "legacyDrawing", "tableParts", "extLst"];
        var positions = worksheet.Elements().Where(e => e.Name.Namespace == S).Select(e => Array.IndexOf(order, e.Name.LocalName)).ToArray();
        return positions.All(p => p >= 0) && positions.SequenceEqual(positions.Order());
    }

    static async Task<object> RulesChecks(string directory, Tools tools)
    {
        string source = Path.Combine(directory, "rules.xlsx");
        RichWorkbook(false).Write(source);
        string output = Path.Combine(directory, "rules-out.xlsx");
        var result = Data(await tools.EditWorkbook(source, output, Revision(source), new([Rules("Data", [],
            [new("K2:K6", "list", ["Yes", "No"]), new("L2:L6", "date", comparison: "greaterThanOrEqual", date1: "2026-01-01", errorMessage: "Use a 2026 date"), new("M2:M6", "whole", comparison: "between", value1: 1, value2: 10)],
            [new("C2:C6", "cellValue", "lessThan", 15, fill: "FFEB9C", fontColor: "9C5700"), new("B2:B6", "colorScale", colors: ["F8696B", "FFEB84", "63BE7B"])],
            [new("A3", "https://example.invalid/item-2", "Item 2"), new("A4", "mailto:synthetic@example.invalid")])])));
        Check(ChangedParts(source, output).SequenceEqual(["xl/styles.xml", "xl/worksheets/_rels/sheet1.xml.rels", "xl/worksheets/sheet1.xml"]),
            "rules change only the worksheet, its relationships (hyperlinks) and styles (differential format)");
        var sheet = PartXml(output, "xl/worksheets/sheet1.xml").Root!;
        Check(InSchemaOrder(sheet), "new worksheet elements are inserted in schema order before printOptions/extLst");
        var structures = Data(tools.InspectWorkbook(output, detail: "structures", maxStructureItems: 50)).GetProperty("result").GetProperty("items").EnumerateArray()
            .Where(i => i.TryGetProperty("structure", out var s) && s.GetString() == "dataValidation" && i.GetProperty("sheet").GetString() == "Data").ToArray();
        string? Formula(string sqref, string name) => structures.Single(v => v.GetProperty("sqref").GetString() == sqref).GetProperty(name).GetString();
        Check(structures.Length == 6 && Formula("K2:K6", "formula1") == "\"Yes,No\"" && Formula("L2:L6", "formula1") == "46023" && Formula("M2:M6", "formula2") == "10",
            "inspect_workbook reads the written list, date (2026-01-01 = serial 46023) and whole-number validations beside the existing ones");
        var rules = sheet.Descendants(S + "cfRule").ToArray();
        var dxfs = PartXml(output, "xl/styles.xml").Root!.Element(S + "dxfs")!.Elements().ToArray();
        Check(rules.Length == 4 && (string?)rules[2].Attribute("priority") == "3" && (string?)rules[2].Attribute("operator") == "lessThan" && (string?)rules[2].Attribute("dxfId") == "1" &&
            dxfs.Length == 2 && rules[3].Descendants(S + "color").Count() == 3, "conditional formats get new priorities and an appended differential format; the colour scale has three colours");
        var links = sheet.Element(S + "hyperlinks")!.Elements().ToArray();
        var relationships = PartXml(output, "xl/worksheets/_rels/sheet1.xml.rels").Root!.Elements().ToArray();
        Check(links.Length == 3 && relationships.Count(r => (string?)r.Attribute("TargetMode") == "External") == 3 &&
            relationships.Any(r => (string?)r.Attribute("Target") == "mailto:synthetic@example.invalid"), "hyperlinks are written as external relationships beside the existing one");

        async Task Invalid(SheetInput request, string label)
        {
            string target = Path.Combine(directory, "rules-invalid-" + Guid.NewGuid().ToString("N")[..8] + ".xlsx");
            Error(await tools.EditWorkbook(source, target, Revision(source), new([request])), "invalid_input", label);
            Check(!File.Exists(target), label + " publishes nothing");
        }
        await Invalid(Rules("Data", [], [new("E3:E4", "list", ["A"])]), "a validation overlapping an existing one is refused");
        await Invalid(Rules("Data", [], [new("J2", "list", ["A"])]), "a validation overlapping an x14 extension validation is refused");
        await Invalid(Rules("Data", [], [new("K2", "list", ["A,B"])]), "list items containing commas are refused");
        await Invalid(Rules("Data", [], [new("K2", "date", date1: "2026-02-30")]), "invalid dates are refused");
        await Invalid(Rules("Data", [], formats: [new("C2", "colorScale", colors: ["FF0000"])]), "a one-colour scale is refused");
        await Invalid(Rules("Data", [], formats: [new("C2", "cellValue", "greaterThan", 1)]), "a cell-value format without fill or font colour is refused");
        await Invalid(Rules("Data", [], hyperlinks: [new("B2", "https://example.invalid/other")]), "replacing an existing cell hyperlink is refused");
        await Invalid(Rules("Data", [], hyperlinks: [new("K9", "javascript:alert(1)")]), "non-http/https/mailto hyperlink targets are refused");
        await Invalid(Rules("Data", [], hyperlinks: [new("K9", "file:///C:/synthetic.txt")]), "file hyperlink targets are refused");

        // A new workbook with rules (no formulas, so no native recalculation is needed).
        string created = Path.Combine(directory, "rules-created.xlsx");
        Data(await tools.CreateWorkbook(created, RulesBook()));
        Check(InSchemaOrder(PartXml(created, "xl/worksheets/sheet1.xml").Root!), "create_workbook writes rules in schema order");
        return new { validations = 3, conditionalFormats = 2, hyperlinks = 2 };
    }

    static WorkbookInput RulesBook() => new([Rules("Scores",
        [C("A1", text: "Score"), C("B1", text: "Review"), C("C1", text: "Link"), .. Enumerable.Range(2, 5).Select(r => C("A" + r, number: r - 1)), C("C2", text: "Site"), .. Enumerable.Range(2, 5).Select(r => C("E" + r, number: r * 10))],
        [new("B2:B6", "list", ["Pass", "Fail"]), new("A2:A6", "decimal", comparison: "between", value1: 0, value2: 10)],
        [new("A2:A6", "cellValue", "greaterThan", 3, fill: "FF0000"), new("E2:E6", "colorScale", colors: ["FFFFFF", "63BE7B"])],
        [new("C2", "https://example.invalid/site", "Synthetic site")])]);

    // --office: Excel opens the rules without repair and applies the conditional format.
    // A workbook with formulas and a link: Excel recalculates with the stored link values, and an
    // edit is refused when a formula needs the linked file itself.
    static async Task LinkedNative(string directory, Tools tools)
    {
        string Build(string name, string formula, string cached)
        {
            string path = Path.Combine(directory, name);
            ExcelDirectVerification.Package(path, [new("Data", $"<worksheet xmlns='{ReadingPackage.S}'><sheetData><row r='1'><c r='A1'><v>2</v></c><c r='B1'><f>{formula}</f><v>{cached}</v></c><c r='C1'><f>A1+B1</f><v>{int.Parse(cached) + 2}</v></c></row></sheetData></worksheet>")],
                "<externalReferences><externalReference r:id='x1'/></externalReferences>", new()
                {
                    ["xl/externalLinks/externalLink1.xml"] = ($"<externalLink xmlns='{ReadingPackage.S}'><externalBook xmlns:r='{ReadingPackage.R}' r:id='rId1'><sheetNames><sheetName val='List'/></sheetNames><sheetDataSet><sheetData sheetId='0'><row r='1'><cell r='A1'><v>40</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>", "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"),
                    ["xl/externalLinks/_rels/externalLink1.xml.rels"] = ($"<Relationships xmlns='{ReadingPackage.P}'><Relationship Id='rId1' Type='{ReadingPackage.R}/externalLinkPath' Target='../team/other.xlsx' TargetMode='External'/></Relationships>", null)
                }, $"<Relationship Id='x1' Type='{ReadingPackage.R}/externalLink' Target='externalLinks/externalLink1.xml'/>");
            return path;
        }
        string source = Build("linked.xlsx", "[1]List!A1", "40"), output = Path.Combine(directory, "linked-edited.xlsx");
        Data(await tools.EditWorkbook(source, output, Revision(source), new([Rules("Data", [C("A1", number: 5)])])));
        var cells = Cells(output, "Data", "A1:C1");
        using (var before = ZipFile.OpenRead(source)) using (var after = ZipFile.OpenRead(output))
        {
            static string Part(ZipArchive zip, string name) { using var reader = new StreamReader(zip.GetEntry(name)!.Open()); return reader.ReadToEnd(); }
            Check(cells["B1"].Value == "40" && cells["C1"].Value == "45" && cells["B1"].Formula == "[1]List!A1" && new[] { "xl/externalLinks/externalLink1.xml", "xl/externalLinks/_rels/externalLink1.xml.rels" }.All(p => Part(before, p) == Part(after, p)),
                "an edit recalculates with the stored value of a link and carries the link unchanged");
        }
        string needsFile = Build("linked-sumif.xlsx", "SUMIF([1]List!A1:A1,40)", "40"), refused = Path.Combine(directory, "linked-sumif-edited.xlsx");
        Error(await tools.EditWorkbook(needsFile, refused, Revision(needsFile), new([Rules("Data", [C("A1", number: 5)])])), "unsupported_edit", "a formula that needs the linked file refuses the edit instead of becoming an error");
        Check(!File.Exists(refused), "nothing is written for it");
    }

    static async Task RulesNative(string directory, Tools tools, List<OwnedIdentity> identities)
    {
        await LinkedNative(directory, tools);
        string created = Path.Combine(directory, "rules-native.xlsx");
        Data(await tools.CreateWorkbook(created, RulesBook()));
        var data = Data(await tools.ReadNativeRange(created, "Scores", "A2:A6", appearance: true));
        var items = NativeValues(data, identities);
        string? Fill(string address) => items[address].GetProperty("display").TryGetProperty("fillColor", out var color) ? color.GetString() : null;
        Check(Fill("A5") == "FF0000" && Fill("A6") == "FF0000" && Fill("A2") is null,
            "Excel opens the written rules without repair; the cell-value format fills A5:A6 (values > 3) red (FF0000, as read writes colours) and leaves A2 without a fill");
        string edited = Path.Combine(directory, "rules-native-edited.xlsx");
        Data(await tools.EditWorkbook(created, edited, Revision(created), new([Rules("Scores", [C("A2", number: 9)])])));
        items = NativeValues(Data(await tools.ReadNativeRange(edited, "Scores", "A2", appearance: true)), identities);
        Check(items["A2"].GetProperty("display").GetProperty("fillColor").GetString() == "FF0000", "after a value edit Excel re-evaluates the carried conditional format (A2=9 is now red)");
    }
}
