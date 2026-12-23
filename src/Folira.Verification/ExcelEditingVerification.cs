using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using static Folira.ReadingPackage;

namespace Folira;

// excel-edit-test <fresh-directory> [--office]. Synthetic fixtures only. The default run
// covers editing of Excel-saved package structures, preservation of untargeted content,
// the remaining refusals, append_rows and replace_values without Office; --office adds
// owned native Excel round trips (Excel-saved inputs, repair detection, shared formulas).
public static partial class ExcelEditingVerification
{
    static void Check(bool value, string label)
    {
        if (!value)
            throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static JsonElement Data(CallToolResult result)
    {
        using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true)
            throw new InvalidOperationException(json.RootElement.ToString());
        return json.RootElement.GetProperty("data").Clone();
    }

    static JsonElement Error(CallToolResult result, string code, string label)
    {
        using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        var error = json.RootElement.GetProperty("error");
        string? actual = error.ValueKind == JsonValueKind.Object ? error.GetProperty("code").GetString() : null;
        Check(result.IsError == true && actual == code, label + " (" + actual + ")");
        return json.RootElement.Clone();
    }

    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

    static Dictionary<string, byte[]> PartsOf(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        return zip.Entries.ToDictionary(e => e.FullName, e =>
        {
            using var stream = e.Open();
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            return memory.ToArray();
        }, StringComparer.Ordinal);
    }

    static XDocument Parse(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var reader = Reader(stream);
        return XDocument.Load(reader);
    }

    static XDocument PartXml(string path, string part) => Parse(PartsOf(path)[part]);

    static string[] ChangedParts(string before, string after)
    {
        var a = PartsOf(before);
        var b = PartsOf(after);
        return a.Keys.Union(b.Keys).Where(k => !a.TryGetValue(k, out var x) || !b.TryGetValue(k, out var y) || !x.AsSpan().SequenceEqual(y)).Order().ToArray();
    }

    static Dictionary<string, StoredCell> Cells(string path, string sheet, string range)
    {
        using var reader = new WorkbookReader(path);
        return reader.Selected(sheet, range, default);
    }

    // The edited worksheet equals the original once the targeted cells, rows created for
    // them, widened row spans and the widened dimension are set aside.
    static bool SameExceptTargets(XDocument before, XDocument after, IEnumerable<string> targets)
    {
        var addresses = targets.ToHashSet(StringComparer.Ordinal);
        var a = new XDocument(before);
        var b = new XDocument(after);
        foreach (var doc in new[] { a, b })
            doc.Descendants(S + "c").Where(c => addresses.Contains((string?)c.Attribute("r") ?? "")).ToArray().Remove();
        var originalRows = a.Descendants(S + "row").ToDictionary(r => (string)r.Attribute("r")!);
        foreach (var row in b.Descendants(S + "row").ToArray())
        {
            if (!originalRows.TryGetValue((string)row.Attribute("r")!, out var original))
            {
                if (row.HasElements)
                    return false;
                row.Remove();
                continue;
            }
            row.SetAttributeValue("spans", (string?)original.Attribute("spans"));
        }
        b.Root!.Element(S + "dimension")?.SetAttributeValue("ref", (string?)a.Root!.Element(S + "dimension")?.Attribute("ref"));
        return PackageWriter.SameNodes(a, b);
    }

    static bool Same(XElement a, XElement b) => PackageWriter.SameNodes(new XDocument(new XElement(a)), new XDocument(new XElement(b)));

    static void Refused(string source, WorkbookInput input, string label)
    {
        string output = Path.Combine(Path.GetDirectoryName(source)!, "refused-" + Guid.NewGuid().ToString("N") + ".xlsx");
        string? message = null;
        try { PackageWriter.Workbook(source, output, input, true); }
        catch (FoliraException e) when (e.Code == "unsupported_edit") { message = e.Message; }
        Check(message is not null && !File.Exists(output), label + (message is null ? "" : " [" + message + "]"));
    }

    static string Accepted(string source, WorkbookInput input, string label)
    {
        string output = Path.Combine(Path.GetDirectoryName(source)!, "accepted-" + Guid.NewGuid().ToString("N") + ".xlsx");
        PackageWriter.Workbook(source, output, input, true);
        Check(File.Exists(output), label);
        return output;
    }

    static string Variant(string directory, string name, bool formulas, Action<Parts> change)
    {
        var parts = RichWorkbook(formulas);
        change(parts);
        string path = Path.Combine(directory, name + ".xlsx");
        parts.Write(path);
        return path;
    }

    static WorkbookInput Edit(string sheet, params CellInput[] cells) => new([new(sheet, cells)]);

    static CellInput C(string address, string? text = null, double? number = null, bool? boolean = null, string? formula = null, CellStyle? style = null, bool clear = false)
        => new(address, text, number, boolean, formula, style, clear);

    public static async Task RunAsync(string directory, bool office)
    {
        if (Directory.Exists(directory))
            throw new ArgumentException("Use a fresh excel-edit-test evidence directory");
        Directory.CreateDirectory(directory);
        var policy = new FilePolicy([directory]);
        var evidence = new Dictionary<string, object>();
        string? previousDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        try
        {
            // Direct checks run with Office disabled so that nothing can activate it by accident.
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
            using (var tools = new Tools(policy))
            {
                evidence["preservation"] = await Preservation(directory, tools);
                evidence["calculationChain"] = await CalculationChain(directory, tools);
                evidence["refusals"] = Refusals(directory);
                evidence["appendRows"] = await AppendRowsChecks(directory, tools);
                evidence["replaceValues"] = await ReplaceValuesChecks(directory, tools);
                evidence["rules"] = await RulesChecks(directory, tools);
                evidence["followups"] = FollowupChecks(directory, tools);
                evidence["review"] = ReviewChecks(directory);
            }
            await ProtocolChecks(directory);
        }
        catch (Exception e)
        {
            Console.Error.WriteLine(e);
            throw;
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previousDisabled); }
        if (office)
        {
            try { evidence["native"] = await NativeChecks(directory, policy); }
            catch (Exception e)
            {
                Console.Error.WriteLine(e);
                throw;
            }
            finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previousDisabled); }
        }
        else
            Console.WriteLine("SKIP: native Excel round trips require --office; direct checks completed.");
        await File.WriteAllTextAsync(Path.Combine(directory, "excel-edit.json"), JsonSerializer.Serialize(new { status = "pass", office, evidence }, Program.Json));
        Console.WriteLine("Excel editing verification complete; synthetic fixtures only.");
    }

    // Goal 1: Excel-saved structures are carried; only targeted cells and required parts change.
    static async Task<object> Preservation(string directory, Tools tools)
    {
        string source = Path.Combine(directory, "rich-values.xlsx");
        RichWorkbook(false).Write(source);
        string output = Path.Combine(directory, "rich-values-edited.xlsx");
        string[] targets = ["A2", "C3", "K2", "A9", "J3"];
        var result = Data(await tools.EditWorkbook(source, output, Revision(source), Edit("Data",
            C("A2", text: "EDITED"), C("C3", number: 99), C("K2", text: "added"), C("A9", number: 7), C("J3", text: "C3"))));
        string notes = result.GetProperty("notes").ToString();
        Check(notes.Contains("Charts are carried") && notes.Contains("Data validation") && notes.Contains("inline strings"),
            "edit_workbook accepts the Excel-like package and discloses carried charts, validations and inline text");
        var changed = ChangedParts(source, output);
        int carried = PartsOf(source).Count - changed.Length;
        Check(changed.SequenceEqual(["xl/sharedStrings.xml", "xl/worksheets/sheet1.xml"]),
            $"only the edited worksheet and the shared-string table change; {carried} other parts (theme, styles, calcChain-free workbook, docProps, table, chart, drawing, note, VML, printer settings, relationships, content types) are byte-identical");
        var sstBefore = PartXml(source, "xl/sharedStrings.xml");
        var sstAfter = PartXml(output, "xl/sharedStrings.xml");
        int countBefore = (int)sstBefore.Root!.Attribute("count")!, countAfter = (int)sstAfter.Root!.Attribute("count")!;
        Check(countAfter == countBefore - 1 && (string?)sstAfter.Root.Attribute("uniqueCount") == (string?)sstBefore.Root.Attribute("uniqueCount"),
            $"shared-string count drops by the one replaced shared reference ({countBefore} -> {countAfter}); uniqueCount and indexes unchanged");
        sstAfter.Root.SetAttributeValue("count", countBefore);
        Check(PackageWriter.SameNodes(sstBefore, sstAfter), "shared-string items are node-identical apart from the count");
        var sheetBefore = PartXml(source, "xl/worksheets/sheet1.xml");
        var sheetAfter = PartXml(output, "xl/worksheets/sheet1.xml");
        Check(SameExceptTargets(sheetBefore, sheetAfter, targets),
            "the edited worksheet is node-identical outside the targeted cells (sheetPr, views, x14ac attributes, merges, conditional formats, validations, hyperlinks, print settings, note, extLst)");
        string? Spans(XDocument sheet, string row) => (string?)sheet.Descendants(S + "row").Single(r => (string?)r.Attribute("r") == row).Attribute("spans");
        Check(Spans(sheetAfter, "2") == "1:11" && Spans(sheetAfter, "3") == "1:10" && Spans(sheetAfter, "4") == "1:9" && (string?)sheetAfter.Root!.Element(S + "dimension")!.Attribute("ref") == "A1:K9",
            "a cell added outside a row's spans widens that hint; the declared dimension widens to cover new cells");
        var cells = Cells(output, "Data", "A2:K9");
        Check(cells["A2"].Value == "EDITED" && cells["A2"].ValueType == "string" && cells["C3"].Value == "99" && cells["K2"].Value == "added" && cells["A9"].Value == "7" && cells["J3"].Value == "C3",
            "targeted values read back through the direct reader");
        var original = Cells(source, "Data", "A1:J9");
        var edited = Cells(output, "Data", "A1:J9");
        Check(original.Keys.Where(k => !targets.Contains(k)).All(k => edited.TryGetValue(k, out var c) && c == original[k]) &&
            edited["D3"].Interpretation is not null && edited["B2"].Value == "Name 1" && edited["H1"].Value == "Merged",
            "every untargeted cell (shared strings, rich text, numbers, formatted dates) reads back unchanged");

        // Style edits append to styles.xml without moving existing indexes or extension data.
        string styled = Accepted(source, Edit("Data", C("D3", style: new(numberFormat: "0.000", bold: true))), "style edit on an Excel-like workbook is accepted");
        Check(ChangedParts(source, styled).SequenceEqual(["xl/styles.xml", "xl/worksheets/sheet1.xml"]), "a style edit changes only styles.xml and the edited worksheet");
        var stylesBefore = PartXml(source, "xl/styles.xml").Root!;
        var stylesAfter = PartXml(styled, "xl/styles.xml").Root!;
        var xfsBefore = stylesBefore.Element(S + "cellXfs")!.Elements().ToArray();
        var xfsAfter = stylesAfter.Element(S + "cellXfs")!.Elements().ToArray();
        string[] order = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];
        var positions = stylesAfter.Elements().Select(e => Array.IndexOf(order, e.Name.LocalName)).ToArray();
        Check(xfsAfter.Length == xfsBefore.Length + 1 && xfsBefore.Zip(xfsAfter).All(p => Same(p.First, p.Second)) &&
            Same(stylesBefore.Element(S + "dxfs")!, stylesAfter.Element(S + "dxfs")!) && Same(stylesBefore.Element(S + "extLst")!, stylesAfter.Element(S + "extLst")!) && stylesAfter.Elements().Last().Name.LocalName == "extLst" &&
            positions.SequenceEqual(positions.Order()), "new cell format appended; existing formats, dxfs and extLst unchanged; collections stay in schema order");
        Check(Cells(styled, "Data", "D3")["D3"].NumberFormat == "0.000", "styled cell reads back its new number format");

        using (var zip = ZipFile.OpenRead(output))
            Check(zip.Entries.Count == PartsOf(source).Count, "no part was added or dropped");

        // Row heights set ht/customHeight on the row element only; a missing row is created in order.
        string heights = Accepted(source, new([new("Data", [], rows: [new(2, 31.5), new(20, 48)])]), "row heights on an Excel-like workbook are accepted");
        var heightsBefore = PartXml(source, "xl/worksheets/sheet1.xml");
        var heightsAfter = PartXml(heights, "xl/worksheets/sheet1.xml");
        var row2 = heightsAfter.Descendants(S + "row").Single(r => (string?)r.Attribute("r") == "2");
        var rowNumbers = heightsAfter.Descendants(S + "row").Select(r => (int)r.Attribute("r")!).ToArray();
        Check((string?)row2.Attribute("ht") == "31.5" && (string?)row2.Attribute("customHeight") == "1" && (string?)row2.Attribute("spans") == Spans(heightsBefore, "2")
            && row2.Elements().Count() == heightsBefore.Descendants(S + "row").Single(r => (string?)r.Attribute("r") == "2").Elements().Count(),
            "a row height sets ht and customHeight and keeps the row's cells and other attributes");
        Check((string?)heightsAfter.Descendants(S + "row").Single(r => (string?)r.Attribute("r") == "20").Attribute("ht") == "48" && rowNumbers.SequenceEqual(rowNumbers.Order()),
            "a height for a row without cells creates that row in row order");
        Check(ChangedParts(source, heights).SequenceEqual(["xl/worksheets/sheet1.xml"]), "row heights change only the edited worksheet");
        foreach (var (rows, label) in new (RowInput[], string)[] { ([new(0, 20)], "row 0"), ([new(2, 0)], "zero height"), ([new(2, 410)], "height above 409 points"), ([new(2, 20), new(2, 30)], "duplicate row"), ([new(2, double.NaN)], "non-finite height") })
        {
            string refusedPath = Path.Combine(directory, "heights-refused.xlsx");
            string? message = null;
            try { PackageWriter.Workbook(source, refusedPath, new([new("Data", [], rows: rows)]), true); }
            catch (InputException e) { message = e.Message; }
            Check(message?.StartsWith("rows", StringComparison.Ordinal) == true && !File.Exists(refusedPath), "row height refused as invalid_input naming rows: " + label + " [" + message + "]");
        }
        return new { carriedParts = carried, changedParts = changed, sharedStringCount = new { before = countBefore, after = countAfter } };
    }

    // calcChain is kept for constant edits and removed with its relationship and override
    // when formulas are added or removed; unchanged caches keep sheet bytes.
    static async Task<object> CalculationChain(string directory, Tools tools)
    {
        string source = Path.Combine(directory, "rich-formulas.xlsx");
        RichWorkbook(true).Write(source);
        string Calc(string file) => string.Join(",", PartsOf(file).Keys.Where(k => k.Contains("calcChain", StringComparison.Ordinal)));
        bool HasChainReference(string file) => PartXml(file, "xl/_rels/workbook.xml.rels").Descendants().Any(e => ((string?)e.Attribute("Type"))?.EndsWith("/calcChain") == true) ||
            PartXml(file, "[Content_Types].xml").Descendants().Any(e => (string?)e.Attribute("PartName") == "/xl/calcChain.xml");
        string constant = Accepted(source, Edit("Data", C("C3", number: 99), C("A2", text: "EDITED")), "constant edit next to a shared-formula group is accepted");
        Check(ChangedParts(source, constant).SequenceEqual(["xl/sharedStrings.xml", "xl/worksheets/sheet1.xml"]) && Calc(constant) == "xl/calcChain.xml" && HasChainReference(constant),
            "constant edits keep calcChain, its relationship and override byte-identical");
        var notes = PackageWriter.Workbook(source, Path.Combine(directory, "formula-added.xlsx"), Edit("Data", C("K2", formula: "=C3+1")), true);
        string added = Path.Combine(directory, "formula-added.xlsx");
        Check(Calc(added) == "" && !HasChainReference(added) && notes.Any(n => n.Contains("calculation chain")),
            "adding a formula removes calcChain with its relationship and content-type override, and says so");
        string removed = Accepted(source, Edit("Data", C("G2", number: 5)), "replacing a formula with a constant is accepted");
        Check(Calc(removed) == "" && !HasChainReference(removed), "removing a formula removes calcChain");
        string cleared = Accepted(source, Edit("Table", C("C5", style: new(bold: true))), "a style-only edit of a formula cell is accepted");
        Check(Calc(cleared) == "xl/calcChain.xml", "a style-only edit of a formula cell keeps calcChain");

        // Unchanged caches: a simulated native save with identical caches changes nothing.
        string staged = Path.Combine(directory, "transfer-staged.xlsx"), calculated = Path.Combine(directory, "transfer-calculated.xlsx");
        File.Copy(constant, staged);
        File.Copy(constant, calculated);
        string before = Revision(staged);
        PackageWriter.TransferCalculation(staged, calculated);
        Check(Revision(staged) == before, "cache transplant with unchanged caches leaves the staged package byte-identical");

        string published = Path.Combine(directory, "rich-formulas-published.xlsx");
        Error(await tools.EditWorkbook(source, published, Revision(source), Edit("Data", C("C3", number: 99))), "backend_unavailable",
            "formula-bearing Excel-like workbook reaches mandatory native recalculation instead of unsupported_edit");
        Check(!File.Exists(published), "nothing is published without native recalculation");
        return new { constantEdit = "calcChain kept", formulaAdded = "calcChain removed", formulaRemoved = "calcChain removed" };
    }

    static object Refusals(string directory)
    {
        var data = Edit("Data", C("A2", text: "x"));
        int count = 0;
        void Case(string name, bool formulas, Action<Parts> change, string label, WorkbookInput? input = null)
        {
            Refused(Variant(directory, name, formulas, change), input ?? data, label);
            count++;
        }
        string Sheet1(Parts p) => p["xl/worksheets/sheet1.xml"];
        Case("sheet-protected", false, p => p["xl/worksheets/sheet1.xml"] = Sheet1(p).Replace("<mergeCells", "<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\"/><mergeCells"), "protected target worksheet refused");
        string otherSheet = Variant(directory, "other-sheet-protected", false, p => p["xl/worksheets/sheet1.xml"] = Sheet1(p).Replace("<mergeCells", "<sheetProtection sheet=\"1\"/><mergeCells"));
        Accepted(otherSheet, Edit("Table", C("B2", number: 5)), "protection on an untargeted worksheet does not block edits elsewhere");
        Case("workbook-protected", false, p => p["xl/workbook.xml"] = p["xl/workbook.xml"].Replace("<bookViews>", "<workbookProtection lockStructure=\"1\"/><bookViews>"), "workbook structure protection refused");
        Case("file-sharing", false, p => p["xl/workbook.xml"] = p["xl/workbook.xml"].Replace("<workbookPr", "<fileSharing readOnlyRecommended=\"1\" userName=\"Synthetic\"/><workbookPr"), "write-reservation (fileSharing) refused");
        Case("vba", false, p => p.Add("xl/vbaProject.bin", "base64:AAAA", "application/vnd.ms-office.vbaProject"), "VBA project refused");
        Case("external-link", false, p =>
        {
            p.Add("xl/externalLinks/externalLink1.xml", Xml($"<externalLink xmlns=\"{SNs}\"/>"), Type + "spreadsheetml.externalLink+xml");
            p["xl/_rels/workbook.xml.rels"] = p["xl/_rels/workbook.xml.rels"].Replace("</Relationships>", $"<Relationship Id=\"rId9\" Type=\"{RNs}/externalLink\" Target=\"externalLinks/externalLink1.xml\"/></Relationships>");
        }, "a link part without a workbook (DDE, OLE or unknown) refused");
        string linked = Variant(directory, "workbook-link", false, p =>
        {
            p.Add("xl/externalLinks/externalLink1.xml", Xml($"<externalLink xmlns=\"{SNs}\"><externalBook xmlns:r=\"{RNs}\" r:id=\"rId1\"><sheetNames><sheetName val=\"List\"/></sheetNames></externalBook></externalLink>"), Type + "spreadsheetml.externalLink+xml");
            p["xl/externalLinks/_rels/externalLink1.xml.rels"] = Xml($"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{RNs}/externalLinkPath\" Target=\"../team/other.xlsx\" TargetMode=\"External\"/></Relationships>");
            p["xl/_rels/workbook.xml.rels"] = p["xl/_rels/workbook.xml.rels"].Replace("</Relationships>", $"<Relationship Id=\"rId9\" Type=\"{RNs}/externalLink\" Target=\"externalLinks/externalLink1.xml\"/></Relationships>");
        });
        Accepted(linked, data, "a link to another workbook does not block a targeted edit");
        Case("connections", false, p => p.Add("xl/connections.xml", Xml($"<connections xmlns=\"{SNs}\"/>"), Type + "spreadsheetml.connections+xml"), "data connections refused");
        Case("query-table", false, p => p.Add("xl/queryTables/queryTable1.xml", Xml($"<queryTable xmlns=\"{SNs}\" name=\"q\" connectionId=\"1\"/>"), Type + "spreadsheetml.queryTable+xml"), "query table refused");
        Case("activex", false, p => p.Add("xl/activeX/activeX1.xml", Xml("<ax:ocx xmlns:ax=\"http://schemas.microsoft.com/office/2006/activeX\" ax:classid=\"{00000000-0000-0000-0000-000000000000}\"/>"), "application/vnd.ms-office.activeX+xml"), "ActiveX control part refused");
        Case("ole", false, p => p.Add("xl/embeddings/oleObject1.bin", "base64:AAAA", Type + "oleObject"), "embedded OLE object refused");
        Case("ole-element", false, p => p["xl/worksheets/sheet1.xml"] = Sheet1(p).Replace("<extLst>", "<oleObjects><oleObject progId=\"Package\" shapeId=\"1026\"/></oleObjects><extLst>"), "worksheet oleObjects element refused");
        Case("controls", false, p => p["xl/worksheets/sheet1.xml"] = Sheet1(p).Replace("<extLst>", $"<mc:AlternateContent><mc:Choice Requires=\"x14\"><controls><control shapeId=\"1027\" name=\"Check Box 1\"/></controls></mc:Choice></mc:AlternateContent><extLst>"), "form/ActiveX controls inside markup compatibility refused");
        Case("signature", false, p => p["_rels/.rels"] = p["_rels/.rels"].Replace("</Relationships>", "<Relationship Id=\"rId9\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin\" Target=\"_xmlsignatures/origin.sigs\"/></Relationships>"), "digital signature origin relationship refused (an edit would invalidate it)");
        Case("linked-image", false, p => p["xl/drawings/_rels/drawing1.xml.rels"] = p["xl/drawings/_rels/drawing1.xml.rels"].Replace("</Relationships>", $"<Relationship Id=\"rId2\" Type=\"{RNs}/image\" Target=\"file:///C:/synthetic.png\" TargetMode=\"External\"/></Relationships>"), "external non-hyperlink relationship (linked picture) refused");
        Case("array", true, p => p["xl/worksheets/sheet1.xml"] = Sheet1(p).Replace("</row><row r=\"3\"", "<c r=\"L2\"><f t=\"array\" ref=\"L2\">SUM(C2:C6*2)</f><v>300</v></c></row><row r=\"3\""), "array formulas still refuse the workbook");

        string rich = Variant(directory, "cell-rules", false, _ => { });
        Refused(rich, Edit("Table", C("B5", number: 1)), "table totals-row content edit refused");
        Refused(rich, Edit("Table", C("A1", text: "Renamed")), "table header content edit refused");
        Accepted(rich, Edit("Table", C("A1", style: new(bold: true)), C("B3", number: 9)), "table header style and body value edits accepted");
        Refused(rich, Edit("Data", C("I1", text: "hidden")), "value written into a hidden merged cell refused");
        Accepted(rich, Edit("Data", C("H1", text: "Anchor")), "value written to the merged area's top-left cell accepted");
        string metadata = Variant(directory, "value-metadata", false, p => p["xl/worksheets/sheet1.xml"] = Sheet1(p).Replace("<c r=\"B4\"", "<c r=\"B4\" vm=\"1\"").Replace("<c r=\"B5\"", "<c r=\"B5\" cm=\"1\""));
        Refused(metadata, Edit("Data", C("B4", text: "x")), "cell with value metadata (rich value/data type) refused");
        Refused(metadata, Edit("Data", C("B5", number: 1)), "cell with cell metadata (dynamic array) refused");
        Accepted(metadata, Edit("Data", C("A4", text: "beside")), "cells beside metadata-bearing cells stay editable");

        string pivot = Variant(directory, "pivot", false, p =>
        {
            p.Add("xl/pivotTables/pivotTable1.xml", Xml($"<pivotTableDefinition xmlns=\"{SNs}\" name=\"Pivot1\" cacheId=\"1\" dataCaption=\"Values\"><location ref=\"A20:B25\" firstHeaderRow=\"1\" firstDataRow=\"1\" firstDataCol=\"1\" rowPageCount=\"1\" colPageCount=\"1\"/></pivotTableDefinition>"), Type + "spreadsheetml.pivotTable+xml");
            p.Add("xl/pivotCache/pivotCacheDefinition1.xml", Xml($"<pivotCacheDefinition xmlns=\"{SNs}\" refreshOnLoad=\"0\"><cacheSource type=\"worksheet\"><worksheetSource ref=\"A1:C6\" sheet=\"Data\"/></cacheSource></pivotCacheDefinition>"), Type + "spreadsheetml.pivotCacheDefinition+xml");
            p["xl/worksheets/_rels/sheet3.xml.rels"] = p["xl/worksheets/_rels/sheet3.xml.rels"].Replace("</Relationships>", $"<Relationship Id=\"rId2\" Type=\"{RNs}/pivotTable\" Target=\"../pivotTables/pivotTable1.xml\"/></Relationships>");
            p["xl/_rels/workbook.xml.rels"] = p["xl/_rels/workbook.xml.rels"].Replace("</Relationships>", $"<Relationship Id=\"rId9\" Type=\"{RNs}/pivotCacheDefinition\" Target=\"pivotCache/pivotCacheDefinition1.xml\"/></Relationships>");
        });
        Refused(pivot, Edit("Charts", C("B22", number: 1)), "edit inside a PivotTable body refused");
        Refused(pivot, Edit("Charts", C("A18", text: "filter")), "edit in a PivotTable report-filter area refused");
        var pivotNotes = PackageWriter.Workbook(pivot, Path.Combine(directory, "pivot-source-edit.xlsx"), Edit("Data", C("C3", number: 5)), true);
        Check(pivotNotes.Any(n => n.Contains("PivotTable caches are carried unchanged")), "editing a PivotTable source cell is accepted and discloses the stale pivot cache");

        string chartSheet = Variant(directory, "chart-sheet", false, p =>
        {
            p["xl/workbook.xml"] = p["xl/workbook.xml"].Replace("</sheets>", "<sheet name=\"Chart1\" sheetId=\"4\" r:id=\"rId8\"/></sheets>");
            p["xl/_rels/workbook.xml.rels"] = p["xl/_rels/workbook.xml.rels"].Replace("</Relationships>", $"<Relationship Id=\"rId8\" Type=\"{RNs}/chartsheet\" Target=\"chartsheets/sheet1.xml\"/></Relationships>");
            p.Add("xl/chartsheets/sheet1.xml", Xml($"<chartsheet xmlns=\"{SNs}\" xmlns:r=\"{RNs}\"><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews></chartsheet>"), Type + "spreadsheetml.chartsheet+xml");
        });
        Refused(chartSheet, Edit("Chart1", C("A1", text: "x")), "a chart sheet is not an editable worksheet");
        Accepted(chartSheet, data, "a workbook with a chart sheet stays editable on its worksheets");
        string hyperlinks = Variant(directory, "hyperlink-targets", false, p => p["xl/worksheets/_rels/sheet1.xml.rels"] = p["xl/worksheets/_rels/sheet1.xml.rels"].Replace("https://example.invalid/item-1", "mailto:synthetic@example.invalid"));
        Accepted(hyperlinks, data, "external hyperlink relationships are carried without being resolved or fetched");
        return new { packageRefusals = count, cellRefusals = 9 };
    }
}
