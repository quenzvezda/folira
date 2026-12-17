using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

public static partial class ExcelDirectVerification
{
    static string Formula(string address, string? attributes, string text = "", string value = "0")
        => $"<c r='{address}'><f{(attributes is null ? "" : " " + attributes)}>{System.Security.SecurityElement.Escape(text)}</f><v>{value}</v></c>";

    // Translatable groups: C2:C6 (vertical, absolute and cross-sheet references, C6 is a
    // constant inside the master ref) and D2:F2 (horizontal fill).
    static string CalcSheet()
    {
        string rows = $"<row r='1'>{Text("A1", "A")}{Text("B1", "B")}{Number("E1", "2")}</row>";
        for (int r = 2; r <= 6; r++)
        {
            string c = r switch
            {
                2 => Formula("C2", "t='shared' ref='C2:C6' si='0'", "A2*$E$1+Other!A2+'My Sheet'!B$2"),
                6 => Number("C6", "99"),
                _ => Formula("C" + r, "t='shared' si='0'")
            };
            string d = r == 2 ? Formula("D2", "t='shared' ref='D2:F2' si='1'", "A2+B2") + Formula("E2", "t='shared' si='1'") + Formula("F2", "t='shared' si='1'") : "";
            rows += $"<row r='{r}'>{Number("A" + r, r.ToString())}{Number("B" + r, (r * 10).ToString())}{c}{d}</row>";
        }
        rows += $"<row r='7'>{Number("B7", "1")}</row>";
        return Sheet(rows);
    }

    static string BrokenSheet() => Sheet(
        $"<row r='2'>{Formula("G2", "t='shared' ref='G2:G3' si='2'", "SUM(A:A)")}</row>" +
        $"<row r='3'>{Formula("G3", "t='shared' si='2'")}{Formula("H3", "t='shared' si='9'")}</row>" +
        $"<row r='4'>{Formula("H4", "t='shared' si='2'")}</row>" +
        $"<row r='5'>{Formula("I5", "t='shared' ref='I5:J5' si='3'", "XFD5+1")}{Formula("J5", "t='shared' si='3'")}</row>" +
        $"<row r='6'>{Formula("K6", "t='shared' ref='K6:K7' si='4'", "A6")}{Formula("L6", "t='shared' ref='L6:L7' si='4'", "B6")}</row>" +
        $"<row r='7'>{Formula("K7", "t='shared' si='4'")}</row>");

    // Goal 4: (a) derived follower formulas, (b) editing next to shared groups.
    static object SharedFormulaChecks(string directory, Tools tools)
    {
        var cases = new (string Formula, int Rows, int Columns, string? Expected)[]
        {
            ("B3*2", 1, 0, "B4*2"),
            ("$A$1+A1+$A1+A$1", 1, 1, "$A$1+B2+$A2+B$1"),
            ("SUM(A1:B2)", 2, 1, "SUM(B3:C4)"),
            ("Sheet2!A1+'My Sheet'!$B2+'It''s'!C$3", 1, 1, "Sheet2!B2+'My Sheet'!$B3+'It''s'!D$3"),
            ("IF(A1=\"A1\",\"x\"\"A1\",B1)", 1, 0, "IF(A2=\"A1\",\"x\"\"A1\",B2)"),
            ("LOG10(A1)+TAX2023", 1, 0, "LOG10(A2)+TAX2024"),
            ("Rate2024*A1", 0, 1, "Rate2024*B1"),
            ("{1,2;3,4}+A1", 1, 0, "{1,2;3,4}+A2"),
            ("_xlfn.STDEV.S(A1:A3)", 0, 2, "_xlfn.STDEV.S(C1:C3)"),
            ("SUM(A1:A3 A2:B2)", 1, 0, "SUM(A2:A4 A3:B3)"),
            ("#REF!+A1", 1, 0, "#REF!+A2"),
            ("1.5E+3*A1%", 1, 0, "1.5E+3*A2%"),
            ("Sheet1!MyName+a1", 1, 0, "Sheet1!MyName+A2"),
            ("TRUE", 3, 3, "TRUE"),
            ("SUM(A:A)", 1, 0, null),
            ("SUM($A:$A)", 1, 0, null),
            ("SUM(1:1)", 1, 0, null),
            ("SUM(Table1[Amount])", 1, 0, null),
            ("[1]Sheet1!A1", 1, 0, null),
            ("SUM(Sheet1:Sheet3!A1)", 1, 0, null),
            ("SUM('Sheet1:Sheet3'!A1)", 1, 0, null),
            ("XFD1+1", 0, 1, null),
            ("A1048576", 1, 0, null),
            ("\"unterminated", 1, 0, null),
            ("A1:INDEX(B1:B3,2)", 1, 0, null),
            ("XFE1", 1, 0, null),
            ("@A1", 1, 0, null),
            ("A1:B", 1, 0, null),
        };
        foreach (var c in cases)
        {
            var result = SharedFormulaTranslator.Translate(c.Formula, c.Rows, c.Columns);
            if (result.Formula != c.Expected || (c.Expected is null) != (result.Declined is not null))
                throw new InvalidOperationException($"FAIL: translator case {c.Formula} ({c.Rows},{c.Columns}) gave {result.Formula ?? "declined: " + result.Declined}");
        }
        Check(true, $"translator handles {cases.Count(c => c.Expected is not null)} relative/absolute/mixed/cross-sheet/string/name cases and declines {cases.Count(c => c.Expected is null)} uncertain ones");

        string path = Path.Combine(directory, "shared.xlsx");
        string oversized = Sheet($"<row r='2'>{Formula("A2", "t='shared' ref='A2:A3' si='0'", "1" + string.Concat(Enumerable.Repeat("+1", 32000)))}</row><row r='3'>{Formula("A3", "t='shared' si='0'")}</row>");
        Package(path, [new("Calc", CalcSheet()), new("Broken", BrokenSheet()), new("Other", Sheet("")), new("My Sheet", Sheet("")), new("Oversized", oversized)]);
        Dictionary<string, JsonElement> Cells(string sheet, string range, string format = "detailed")
            => Items(tools.ReadRanges(path, [new(sheet, range)], 200, format: format, maxPageBytes: 220000)).EnumerateArray()
                .ToDictionary(i => i.GetProperty("cell").GetProperty("Address").GetString()!, i => i.GetProperty("cell"));
        string? Derived(JsonElement cell) => cell.TryGetProperty("DerivedFormula", out var f) ? f.GetString() : null;
        string Status(JsonElement cell) => cell.GetProperty("DerivedFormulaStatus").GetString()!;
        var calc = Cells("Calc", "C2:F6");
        Check(calc["C2"].GetProperty("Formula").GetString() == "A2*$E$1+Other!A2+'My Sheet'!B$2" && Derived(calc["C2"]) is null && !calc["C2"].TryGetProperty("DerivedFormulaStatus", out _),
            "shared master keeps its stored text and no derived field");
        Check(Derived(calc["C3"]) == "A3*$E$1+Other!A3+'My Sheet'!B$2" && Derived(calc["C5"]) == "A5*$E$1+Other!A5+'My Sheet'!B$2" && calc["C3"].GetProperty("Formula").GetString() == "" &&
            Status(calc["C3"]).StartsWith("derived from shared master C2", StringComparison.Ordinal) && calc["C3"].GetProperty("Semantics").GetString()!.Contains("not stored text"),
            "vertical followers derive relative, absolute and cross-sheet references, labelled as derived");
        Check(Derived(calc["E2"]) == "B2+C2" && Derived(calc["F2"]) == "C2+D2", "horizontal followers shift columns");
        Check(!calc["D3"].TryGetProperty("FormulaType", out var dType) || dType.ValueKind == JsonValueKind.Null, "cells outside a group are unaffected");
        var skipped = Cells("Calc", "C4", "compact");
        Check(Derived(skipped["C4"]) == "A4*$E$1+Other!A4+'My Sheet'!B$2", "a follower selected without its master's row still derives (master collected while streaming)");
        Check(Derived(Cells("Calc", "F2", "compact")["F2"]) == "C2+D2", "a follower selected without its master's column still derives");
        var broken = Cells("Broken", "G2:L7");
        Check(Derived(broken["G3"]) is null && Status(broken["G3"]).StartsWith("not expanded:") && broken["G3"].GetProperty("Semantics").GetString()!.Contains("not expanded"),
            "whole-column master is declined, not guessed");
        Check(Status(broken["H3"]).Contains("no master"), "orphan follower reported as not expanded");
        Check(Status(broken["H4"]).Contains("outside the master ref range"), "follower outside the master ref is not expanded");
        Check(Status(broken["J5"]).Contains("leaves the worksheet"), "translation beyond column XFD is declined");
        Check(Status(broken["K7"]).Contains("duplicate"), "duplicate masters for one index make followers unexpanded");
        Check(Status(Cells("Oversized", "A3")["A3"]).Contains("malformed"), "an oversized master outside the selection leaves its follower unexpanded instead of failing the read");
        Error(tools.ReadRanges(path, [new("Oversized", "A2")]), "item_limit", "selecting the oversized master itself keeps the existing item_limit refusal");
        var found = Items(tools.FindRows(path, ["Calc"], "A", "4", ["A"], headerRow: 1).Result);
        Check(found[0].GetProperty("matchCount").GetInt32() == 1, "lookup on a sheet with shared formulas still works");

        // (b) editing next to shared groups, verified without Office.
        string editable = Path.Combine(directory, "shared-edit.xlsx");
        Package(editable, [new("Calc", CalcSheet()), new("Other", Sheet("")), new("My Sheet", Sheet(""))]);
        XElement[] FormulaElements(string file) { using var zip = Open(file); return Load(zip, "xl/worksheets/sheet1.xml").Descendants(S + "f").ToArray(); }
        string staged = Path.Combine(directory, "shared-edit-staged.xlsx");
        PackageWriter.Workbook(editable, staged, new([new("Calc", [new("B7", number: 5), new("D3", number: 7)])]), true);
        var original = FormulaElements(editable);
        var edited = FormulaElements(staged);
        Check(original.Length == 7 && edited.Length == 7 && original.Zip(edited).All(p => XNode.DeepEquals(p.First, p.Second) && (string?)p.First.Parent!.Attribute("r") == (string?)p.Second.Parent!.Attribute("r")),
            "edit outside shared groups is transformed and keeps every shared master/follower element unchanged");
        Check(Cells2(staged, "B7") == "5" && Cells2(staged, "D3") == "7", "requested cells outside groups changed");
        foreach (var (address, label) in new[] { ("C3", "follower"), ("C2", "master"), ("C6", "constant inside master ref") })
            RefusedEdit(editable, new([new("Calc", [new(address, number: 1)])]), "edit of a shared-formula " + label + " refused");
        RefusedEdit(editable, new([new("Calc", [new("E2", style: new(bold: true))])]), "style-only edit of a shared follower refused");
        RefusedEdit(editable, new([new("Calc", [new("F2", clear: true)])]), "clearing a shared follower refused");
        string untranslatable = Path.Combine(directory, "shared-untranslatable.xlsx");
        Package(untranslatable, [new("Calc", CalcSheet()), new("Broken", BrokenSheet()), new("Other", Sheet("")), new("My Sheet", Sheet(""))]);
        RefusedEdit(untranslatable, new([new("Calc", [new("B7", number: 5)])]), "workbook with an untranslatable shared group refused even for unrelated cells");
        string array = Path.Combine(directory, "array.xlsx");
        Package(array, [new("Calc", Sheet($"<row r='1'>{Formula("A1", "t='array' ref='A1'", "SUM(B1:B2*C1:C2)")}</row><row r='2'>{Number("B2", "1")}</row>")), new("Other", Sheet(""))]);
        RefusedEdit(array, new([new("Calc", [new("B2", number: 2)])]), "array formulas remain refused");
        string dataTable = Path.Combine(directory, "data-table.xlsx");
        Package(dataTable, [new("Calc", Sheet($"<row r='1'>{Formula("A1", "t='dataTable' ref='A1:A2' dt2D='0' dtr='0' r1='B2'")}</row><row r='2'>{Number("B2", "1")}</row>"))]);
        RefusedEdit(dataTable, new([new("Calc", [new("C2", number: 2)])]), "data-table formulas remain refused");
        string assignName = Path.Combine(directory, "assign-name.xlsx");
        Package(assignName, [new("Calc", Sheet($"<row r='1'>{Formula("A1", "bx='1'", "B2")}</row><row r='2'>{Number("B2", "1")}</row>"))]);
        RefusedEdit(assignName, new([new("Calc", [new("B2", number: 2)])]), "other attributed normal formulas remain refused");
        // ca only schedules recalculation of volatile formulas; the formula text is certain.
        string calcAttribute = Path.Combine(directory, "calculate-always.xlsx");
        Package(calcAttribute, [new("Calc", Sheet($"<row r='1'>{Formula("A1", "ca='1'", "NOW()")}{Formula("B1", "t='shared' ref='B1:B2' si='0' ca='1'", "OFFSET(A1,0,0)")}</row><row r='2'>{Number("A2", "1")}{Formula("B2", "t='shared' si='0' ca='1'")}</row>"))]);
        string calcEdited = Path.Combine(directory, "calculate-always-edited.xlsx");
        PackageWriter.Workbook(calcAttribute, calcEdited, new([new("Calc", [new("C2", number: 2)])]), true);
        Check(SharedFormulaEditing.EffectiveFormulas(XDocument.Parse(Text3(calcEdited))).Values.SequenceEqual(["NOW()", "OFFSET(A1,0,0)", "OFFSET(A2,0,0)"]),
            "calculate-always (ca) normal and shared formulas are editable around and keep their effective text");

        string? priorDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
        try
        {
            string published = Path.Combine(directory, "shared-edit-published.xlsx");
            var result = tools.EditWorkbook(editable, published, Revision(editable), new([new("Calc", [new("B7", number: 5)])])).GetAwaiter().GetResult();
            Error(result, "backend_unavailable", "edit_workbook on a shared-formula workbook now reaches mandatory native recalculation instead of unsupported_edit");
            Check(!File.Exists(published), "no output is published without native recalculation");
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", priorDisabled); }

        // Cache transplant against simulated native outputs (Excel may regroup shared formulas).
        string Simulated(string name, Action<XDocument> change)
        {
            string file = Path.Combine(directory, name);
            File.Copy(staged, file);
            using var zip = ZipFile.Open(file, ZipArchiveMode.Update);
            XDocument sheet;
            using (var stream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())
            using (var reader = Reader(stream))
                sheet = XDocument.Load(reader);
            foreach (var cell in sheet.Descendants(S + "c").Where(c => c.Element(S + "f") is not null))
                cell.Element(S + "v")!.Value = ((string)cell.Attribute("r")!).Length.ToString() + "00";
            change(sheet);
            ReadingFixtures.Put(zip, "xl/worksheets/sheet1.xml", sheet.ToString(SaveOptions.DisableFormatting));
            return file;
        }
        XElement CellOf(XDocument sheet, string address) => sheet.Descendants(S + "c").Single(c => (string?)c.Attribute("r") == address);
        string regrouped = Simulated("calculated-regrouped.xlsx", sheet =>
        {
            CellOf(sheet, "C2").Element(S + "f")!.ReplaceWith(new XElement(S + "f", new XAttribute("t", "shared"), new XAttribute("ref", "C2:C3"), new XAttribute("si", "5"), "A2*$E$1+Other!A2+'My Sheet'!B$2"));
            CellOf(sheet, "C3").Element(S + "f")!.ReplaceWith(new XElement(S + "f", new XAttribute("t", "shared"), new XAttribute("si", "5")));
            CellOf(sheet, "C4").Element(S + "f")!.ReplaceWith(new XElement(S + "f", "A4*$E$1+Other!A4+'My Sheet'!B$2"));
            CellOf(sheet, "C5").Element(S + "f")!.ReplaceWith(new XElement(S + "f", new XAttribute("t", "shared"), new XAttribute("ref", "C5"), new XAttribute("si", "7"), "A5*$E$1+Other!A5+'My Sheet'!B$2"));
            CellOf(sheet, "C5").Element(S + "v")!.Value = "42.5";
        });
        string transplanted = Path.Combine(directory, "transplanted.xlsx");
        File.Copy(staged, transplanted);
        PackageWriter.TransferCalculation(transplanted, regrouped);
        var after = FormulaElements(transplanted);
        Check(after.Zip(edited).All(p => XNode.DeepEquals(p.First, p.Second)) && Cells2(transplanted, "C5") == "42.5",
            "regrouped native shared formulas with equal derived text transplant caches and keep the original groups");
        foreach (var (name, change, label) in new (string, Action<XDocument>, string)[]
        {
            ("calculated-changed.xlsx", s => CellOf(s, "C4").Element(S + "f")!.ReplaceWith(new XElement(S + "f", "A4*$E$1+1")), "a follower whose native formula differs refuses the transplant"),
            ("calculated-bx.xlsx", s => CellOf(s, "D2").Element(S + "f")!.SetAttributeValue("bx", "1"), "an added assign-to-name attribute refuses the transplant"),
            ("calculated-array.xlsx", s => CellOf(s, "C3").Element(S + "f")!.ReplaceWith(new XElement(S + "f", new XAttribute("t", "array"), new XAttribute("ref", "C3"), "A3*$E$1+Other!A3+'My Sheet'!B$2")), "a follower turned into an array formula refuses the transplant"),
            ("calculated-orphan.xlsx", s => CellOf(s, "C2").Element(S + "f")!.Attribute("si")!.Value = "8", "native followers without a derivable master refuse the transplant"),
        })
        {
            string target = Path.Combine(directory, "transfer-" + name);
            File.Copy(staged, target);
            string before = Hash(target);
            bool refused = false;
            try { PackageWriter.TransferCalculation(target, Simulated(name, change)); }
            catch (FoliraException e) when (e.Code == "unsupported_edit") { refused = true; }
            Check(refused && Hash(target) == before, label);
        }
        string caTarget = Path.Combine(directory, "transfer-calculated-ca.xlsx");
        File.Copy(staged, caTarget);
        PackageWriter.TransferCalculation(caTarget, Simulated("calculated-ca.xlsx", s => CellOf(s, "D2").Element(S + "f")!.SetAttributeValue("ca", "1")));
        Check(FormulaElements(caTarget).Zip(edited).All(p => XNode.DeepEquals(p.First, p.Second)) && Cells2(caTarget, "D2") == "200",
            "a calculate-always attribute added by the native save keeps the transplant and the original formula elements");
        return new { translatorCases = cases.Length, editRefusals = 9, transplantScenarios = 6, nativeRoundTrip = "covered by excel-edit-test --office" };
    }

    static string Text3(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open());
        return reader.ReadToEnd();
    }

    static string? Cells2(string path, string address)
    {
        using var reader = new WorkbookReader(path);
        return reader.Selected("Calc", address, default).GetValueOrDefault(address)?.Value;
    }

    static void RefusedEdit(string source, WorkbookInput input, string label)
    {
        string output = Path.Combine(Path.GetDirectoryName(source)!, "refused-" + Guid.NewGuid().ToString("N") + ".xlsx");
        bool refused = false;
        try { PackageWriter.Workbook(source, output, input, true); }
        catch (FoliraException e) when (e.Code == "unsupported_edit") { refused = true; }
        Check(refused && !File.Exists(output), label);
    }
}
