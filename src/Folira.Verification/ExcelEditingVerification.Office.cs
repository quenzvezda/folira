using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// --office: owned native Excel round trips. Folira's native open uses DisplayAlerts=false
// and CorruptLoad=xlNormalLoad; under those settings a package that needs repair fails to
// open (Workbooks.Open raises) instead of showing a dialog. A deliberately corrupted control
// proves that here, so a successful native read of an edited output is evidence that Excel
// opened it without repair. A dialog that still appeared would surface as native_timeout.
public static partial class ExcelEditingVerification
{
    static Dictionary<string, JsonElement> NativeValues(JsonElement data, List<OwnedIdentity> identities)
    {
        var native = data.GetProperty("native");
        identities.Add(native.GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!);
        return native.GetProperty("items").EnumerateArray().ToDictionary(i => i.GetProperty("address").GetString()!, i => i);
    }

    static string? NativeText(Dictionary<string, JsonElement> items, string address)
        => items[address].TryGetProperty("nativeValue", out var value) ? value.ToString() : null;

    static void Rewrite(string path, string part, Action<XDocument> change)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        XDocument xml;
        using (var stream = zip.GetEntry(part)!.Open())
        using (var reader = Reader(stream))
            xml = XDocument.Load(reader);
        change(xml);
        zip.GetEntry(part)!.Delete();
        using var output = zip.CreateEntry(part).Open();
        xml.Save(output, SaveOptions.DisableFormatting);
    }

    static string SheetPartOf(string path, string sheet)
    {
        using var reader = new WorkbookReader(path);
        return reader.Sheets.Single(s => s.Name == sheet).Part;
    }

    static XElement[] FormulaElements(string path, string sheet)
        => PartXml(path, SheetPartOf(path, sheet)).Descendants(S + "f").ToArray();

    static async Task<object> NativeChecks(string directory, FilePolicy policy)
    {
        Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "0");
        var identities = new List<OwnedIdentity>();
        var evidence = new Dictionary<string, object>();
        using (var tools = new Tools(policy))
        {
            // An Excel-saved input: Excel opens the hand-built package, recalculates and saves.
            string rich = Path.Combine(directory, "native-rich.xlsx");
            RichWorkbook(true).Write(rich);
            string saved = Path.Combine(directory, "excel-saved.xlsx");
            NativeValues(Data(await tools.RecalculateWorkbook(rich, saved, "Data", "A1:G6", Revision(rich))), identities);
            var savedParts = PartsOf(saved).Keys.Order().ToArray();
            string app = System.Text.Encoding.UTF8.GetString(PartsOf(saved)["docProps/app.xml"]);
            Check(app.Contains("TitlesOfParts") && savedParts.Contains("xl/calcChain.xml") && savedParts.Contains("xl/charts/chart1.xml") && savedParts.Contains("xl/comments1.xml"),
                "Excel re-saved the synthetic workbook (its own app.xml, calcChain, chart, note): " + string.Join(", ", savedParts));
            evidence["excelSavedParts"] = savedParts;

            // Repair controls: packages that need repair fail to open in the native path.
            string brokenChain = Path.Combine(directory, "control-broken-calcchain.xlsx");
            File.Copy(saved, brokenChain);
            Rewrite(brokenChain, "xl/worksheets/sheet1.xml", x => x.Descendants(S + "c").Single(c => (string?)c.Attribute("r") == "G2").Element(S + "f")!.Remove());
            Error(await tools.ReadNativeRange(brokenChain, "Data", "A1:G2"), "native_failed", "control: calcChain naming a cell without a formula fails the native open (repair is never silent)");
            string brokenStyle = Path.Combine(directory, "control-broken-style.xlsx");
            File.Copy(saved, brokenStyle);
            Rewrite(brokenStyle, "xl/worksheets/sheet1.xml", x => x.Descendants(S + "c").First(c => (string?)c.Attribute("r") == "A2").SetAttributeValue("s", 999));
            Error(await tools.ReadNativeRange(brokenStyle, "Data", "A1:G2"), "native_failed", "control: an out-of-range style index fails the native open");

            // Constant edits on the Excel-saved workbook: recalculation and cache transplant.
            string constant = Path.Combine(directory, "excel-saved-constant.xlsx");
            var constantResult = Data(await tools.EditWorkbook(saved, constant, Revision(saved), Edit("Data", C("C3", number: 99), C("A2", text: "EDITED"))));
            var values = Cells(constant, "Data", "A2:G6");
            Check(values["A2"].Value == "EDITED" && values["F3"].Value == "198" && values["G2"].Value == "229" && Cells(constant, "Table", "C5")["C5"].Value == "13.5",
                "edit_workbook on an Excel-saved workbook recalculates dependents through the cache transplant (F3=198, G2=229)");
            var changed = ChangedParts(saved, constant);
            Check(changed.All(p => p is "xl/worksheets/sheet1.xml" or "xl/sharedStrings.xml") && PartsOf(constant).ContainsKey("xl/calcChain.xml"),
                "only the edited worksheet and shared strings change; calcChain and every other Excel-written part stay byte-identical (" + string.Join(", ", changed) + ")");
            var native = NativeValues(Data(await tools.ReadNativeRange(constant, "Data", "A2:G3")), identities);
            Check(NativeText(native, "A2") == "EDITED" && NativeText(native, "F3") == "198", "Excel opens the edited output without repair and reads the edited values");
            evidence["constantEdit"] = new { changed, notes = constantResult.TryGetProperty("notes", out var n) ? n.Clone() : default };

            // Adding a formula removes calcChain; Excel opens the result and computes it.
            string formula = Path.Combine(directory, "excel-saved-formula.xlsx");
            Data(await tools.EditWorkbook(saved, formula, Revision(saved), Edit("Data", C("K2", formula: "=C3*3"), C("G2", number: 5))));
            Check(!PartsOf(formula).ContainsKey("xl/calcChain.xml") && Cells(formula, "Data", "K2")["K2"].Value == "60",
                "adding/removing formulas drops calcChain and the new formula carries a fresh cache");
            native = NativeValues(Data(await tools.ReadNativeRange(formula, "Data", "G2:K2")), identities);
            Check(NativeText(native, "K2") == "60" && NativeText(native, "G2") == "5", "Excel opens the formula-edited output without repair");

            // Excel-saved restructure output, then a targeted edit. restructure_workbook refuses
            // external relationships before activation, so this input has no hyperlink.
            var unlinked = RichWorkbook(true);
            unlinked["xl/worksheets/sheet1.xml"] = System.Text.RegularExpressions.Regex.Replace(unlinked["xl/worksheets/sheet1.xml"], "<hyperlinks>.*</hyperlinks>", "");
            unlinked["xl/worksheets/_rels/sheet1.xml.rels"] = System.Text.RegularExpressions.Regex.Replace(unlinked["xl/worksheets/_rels/sheet1.xml.rels"], "<Relationship Id=\"rId1\"[^>]*/>", "");
            string unlinkedPath = Path.Combine(directory, "native-rich-unlinked.xlsx");
            unlinked.Write(unlinkedPath);
            string restructured = Path.Combine(directory, "excel-restructured.xlsx");
            Data(await tools.RestructureWorkbook(unlinkedPath, restructured, Revision(unlinkedPath), [new("insertRows", sheet: "Data", row: 4)]));
            string afterRestructure = Path.Combine(directory, "excel-restructured-edited.xlsx");
            Data(await tools.EditWorkbook(restructured, afterRestructure, Revision(restructured), Edit("Data", C("C3", number: 55))));
            var shifted = Cells(afterRestructure, "Data", "C2:G7");
            Check(shifted["F3"].Value == "110" && shifted["F7"].Value == "100" && shifted["G2"].Value == "185",
                "restructure_workbook output (Excel-saved) is editable and recalculated (F3=110, F7=100, G2=185)");
            NativeValues(Data(await tools.ReadNativeRange(afterRestructure, "Data", "A1:G7")), identities);

            // append_rows on the Excel-saved workbook: styles copied, fill-down formula continued.
            string appended = Path.Combine(directory, "excel-saved-appended.xlsx");
            var appendResult = Data(await tools.AppendRows(saved, appended, Revision(saved), "Data", [Record(new { Key = "ITEM-6", Amount = 60, Status = "Open" })]));
            var row = Cells(appended, "Data", "A7:F7");
            Check(appendResult.GetProperty("appended").GetProperty("firstRow").GetInt32() == 7 && row["F7"].Formula == "C7*2" && row["F7"].Value == "120" &&
                row["C7"].NumberFormat == Cells(saved, "Data", "C6")["C6"].NumberFormat && !PartsOf(appended).ContainsKey("xl/calcChain.xml"),
                "append_rows on an Excel-saved sheet copies formats, fills the shared formula down (F7=C7*2=120) and drops calcChain");
            native = NativeValues(Data(await tools.ReadNativeRange(appended, "Data", "A7:F7")), identities);
            Check(NativeText(native, "A7") == "ITEM-6" && NativeText(native, "F7") == "120", "Excel opens the appended output without repair");
            evidence["appendRows"] = appendResult.GetProperty("appended").Clone();

            // replace_values on the Excel-saved workbook (formula-bearing, so recalculated).
            string replaced = Path.Combine(directory, "excel-saved-replaced.xlsx");
            var replaceResult = Data(await tools.ReplaceValues(saved, replaced, Revision(saved), "Open", "Pending", 2, sheets: ["Data"]));
            Check(replaceResult.GetProperty("replacement").GetProperty("replaced").GetInt32() == 2 && Cells(replaced, "Data", "E3")["E3"].Value == "Pending" && Cells(replaced, "Data", "F3")["F3"].Value == "40",
                "replace_values on an Excel-saved workbook replaces the constants and keeps recalculated formula caches");
            native = NativeValues(Data(await tools.ReadNativeRange(replaced, "Data", "E2:E6")), identities);
            Check(NativeText(native, "E3") == "Pending" && NativeText(native, "E5") == "Pending" && NativeText(native, "E2") == "Closed", "Excel opens the replaced output without repair");

            await RulesNative(directory, tools, identities);
            evidence["sharedFormulas"] = await SharedFormulaNative(directory, tools, identities);

            var close = Data(await tools.CloseNativeSession());
            Check(close.GetProperty("lastCleanup").GetString() is "graceful" or "stopped_after_quit" or "recovered" && identities.All(i => i.Exited()),
                $"no owned Excel process remains ({identities.Select(i => i.Pid).Distinct().Count()} owned processes observed)");
        }
        Check(Directory.GetDirectories(directory, ".folira-*").Length == 0 && !Office.NativeQuarantined, "no retained staging directories or native quarantine");
        return evidence;
    }

    // Goal 2: shared-formula workbooks through Excel's recalculated save and through
    // restructure_workbook -> edit_workbook -> read_ranges.
    static async Task<object> SharedFormulaNative(string directory, Tools tools, List<OwnedIdentity> identities)
    {
        string source = Path.Combine(directory, "fill-down.xlsx");
        SharedFormulaWorkbook().Write(source);
        string edited = Path.Combine(directory, "fill-down-edited.xlsx");
        Data(await tools.EditWorkbook(source, edited, Revision(source), Edit("Fill", C("A3", number: 7))));
        var cells = Cells(edited, "Fill", "A2:D8");
        Check(cells["B3"].Value == "70" && cells["C3"].Value == "80" && cells["C6"].Value == "200" && cells["B8"].Value == "80" && cells["C8"].Value == "90",
            "Excel's recalculated save passes the effective-formula comparison; shared followers get fresh caches (B3=70, C6=200, C8=90)");
        var before = FormulaElements(source, "Fill");
        var after = FormulaElements(edited, "Fill");
        Check(before.Length == after.Length && before.Zip(after).All(p => XNode.DeepEquals(p.First, p.Second)), "the original shared-formula elements are kept unchanged");

        // How Excel itself writes these groups when it saves (recorded as evidence).
        string excelSaved = Path.Combine(directory, "fill-down-excel-saved.xlsx");
        NativeValues(Data(await tools.RecalculateWorkbook(source, excelSaved, "Fill", "A1:D8", Revision(source))), identities);
        var excelFormulas = FormulaElements(excelSaved, "Fill").Select(f => (string?)f.Parent!.Attribute("r") + ": " + string.Join(" ", f.Attributes().Select(a => a.Name.LocalName + "=" + a.Value)) + " [" + f.Value + "]").ToArray();
        Console.WriteLine("INFO: Excel-saved shared formulas: " + string.Join(" | ", excelFormulas));

        string restructured = Path.Combine(directory, "fill-down-restructured.xlsx");
        Data(await tools.RestructureWorkbook(source, restructured, Revision(source), [new("insertRows", sheet: "Fill", row: 4)]));
        string final = Path.Combine(directory, "fill-down-final.xlsx");
        Data(await tools.EditWorkbook(restructured, final, Revision(restructured), Edit("Fill", C("A2", number: 2), C("A4", number: 9))));
        var read = Data(tools.ReadRanges(final, [new("Fill", "A2:C9")], 200, format: "detailed", maxPageBytes: 220000)).GetProperty("result").GetProperty("items").EnumerateArray()
            .ToDictionary(i => i.GetProperty("cell").GetProperty("Address").GetString()!, i => i.GetProperty("cell"));
        string? Formula(string address)
        {
            var cell = read[address];
            if (cell.TryGetProperty("DerivedFormula", out var derived) && derived.ValueKind == JsonValueKind.String)
                return derived.GetString();
            return cell.GetProperty("Formula").ValueKind == JsonValueKind.String ? cell.GetProperty("Formula").GetString() : null;
        }
        string Value(string address) => read[address].GetProperty("Value").GetString()!;
        // After inserting row 4: B column rows 2,3,5,6,7 hold A*10; the new row 4 is empty.
        Check(Formula("B2") == "A2*10" && Formula("B5") == "A5*10" && Formula("B7") == "A7*10" && Value("B2") == "20" && Value("B5") == "30" && Value("B7") == "50",
            "restructure_workbook -> edit_workbook -> read_ranges on a fill-down workbook: followers derive A{row}*10 with fresh caches");
        Check(Formula("C5") == "C3+B5" && Value("C3") == "40" && Value("C5") == "70",
            "the running-total group is adjusted by Excel and recalculated after the edit");
        return new { excelSavedFormulas = excelFormulas };
    }
}
