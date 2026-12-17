using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// restructure-test <fresh-directory> [--office]. Synthetic fixtures only. The default run
// covers validation, pre-activation refusals, publication preconditions and controlled
// fake-worker faults without Office; --office exercises the owned native Excel path.
public static class RestructureVerification
{
    static void Check(bool value, string label)
    {
        if (!value) throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static JsonElement Data(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true) throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }

    static void Error(CallToolResult result, string code, string label)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        string? actual = doc.RootElement.GetProperty("error").ValueKind == JsonValueKind.Object
            ? doc.RootElement.GetProperty("error").GetProperty("code").GetString() : null;
        Check(result.IsError == true && actual == code, label + " (" + actual + ")");
    }

    static async Task Failure(Func<Task> call, string code, string label)
    {
        try
        {
            await call();
            throw new InvalidOperationException("FAIL: expected " + code + " for " + label);
        }
        catch (FoliraException e) { Check(e.Code == code, label + " (" + e.Code + ")"); }
    }

    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

    static void Put(string path, string part, string xml)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        zip.GetEntry(part)?.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(part).Open(), new UTF8Encoding(false));
        writer.Write(xml);
    }

    static string Text(string path, string part)
    {
        using var zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry(part)!.Open());
        return reader.ReadToEnd();
    }

    static string SheetPart(string path, string sheet)
    {
        using var reader = new WorkbookReader(path);
        return reader.Sheets.Single(s => s.Name == sheet).Part;
    }

    static Dictionary<string, StoredCell> Cells(string path, string sheet, string range)
    {
        using var reader = new WorkbookReader(path);
        return reader.Selected(sheet, range, default);
    }

    static bool NativeRunning(Tools tools)
        => JsonSerializer.SerializeToElement(tools.GetCapabilities()).GetProperty("data").GetProperty("nativeExcel").GetProperty("running").GetBoolean();

    static RestructureOperation[] Ops(params RestructureOperation[] operations) => operations;

    public static async Task RunAsync(string directory, bool office)
    {
        Directory.CreateDirectory(directory);
        var policy = new FilePolicy([directory]);
        string? previousDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        try
        {
            // Direct-only runs disable Office so that no check can activate it by accident.
            if (!office) Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
            using (var tools = new Tools(policy))
            {
                await Validation(tools, directory);
                await Refusals(tools, directory, office);
            }
            await FakeWorker(policy, directory);
            await Protocol(directory);
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previousDisabled); }
        if (!office)
        {
            Console.WriteLine("SKIP: native restructure fixtures require --office; validation, refusals and fake-worker faults completed.");
            return;
        }
        await Native(policy, directory);
        Console.WriteLine("Restructure verification complete; synthetic fixtures only.");
    }

    static WorkbookInput PlainBook() => new([
        new("Data", [new("A1", text: "Key"), new("B1", text: "Amount"), new("A2", text: "ITEM-1"), new("B2", number: 10)]),
        new("Summary", [new("A1", text: "Summary"), new("A2", text: "Left"), new("B2", text: "Right")])]);

    static async Task Validation(Tools tools, string directory)
    {
        string source = Path.Combine(directory, "validation.xlsx");
        Data(await tools.CreateWorkbook(source, PlainBook()));
        string revision = Revision(source), output = Path.Combine(directory, "validation-out.xlsx");
        async Task Invalid(RestructureOperation[]? operations, string label)
            => Error(await tools.RestructureWorkbook(source, output, revision, operations!), "invalid_operation", label);

        await Invalid([], "empty operation list refused");
        await Invalid(Enumerable.Repeat(new RestructureOperation("deleteSheet", sheet: "Data"), 33).ToArray(), "more than 32 operations refused");
        await Invalid(Ops(new RestructureOperation("sortRows", sheet: "Data")), "unknown operation type refused");
        await Invalid(Ops(new RestructureOperation("insertRows", sheet: "Data")), "insertRows without row refused");
        await Invalid(Ops(new RestructureOperation("insertRows", sheet: "Data", row: 1, count: 10_001)), "row count bound enforced");
        await Invalid(Ops(new RestructureOperation("deleteRows", sheet: "Data", row: 1_048_576, count: 2)), "rows past the worksheet edge refused");
        await Invalid(Ops(new RestructureOperation("insertColumns", sheet: "Data", column: 16_384, count: 2)), "columns past the worksheet edge refused");
        await Invalid(Ops(new RestructureOperation("renameSheet", sheet: "Data", name: "Bad/Name")), "invalid sheet name refused");
        await Invalid(Ops(new RestructureOperation("addSheet", name: "History")), "reserved sheet name refused");
        await Invalid(Ops(new RestructureOperation("deleteSheet", sheet: "Data", row: 2)), "unused field refused instead of ignored");
        await Invalid(Ops(new RestructureOperation("moveSheet", sheet: "Data")), "moveSheet requires before or after");
        await Invalid(Ops(new RestructureOperation("mergeCells", sheet: "Data", range: "A1")), "single-cell merge refused");
        await Invalid(Ops(new RestructureOperation("mergeCells", sheet: "Data", range: "A1:Z1000")), "oversized merge range refused");
        // Sequence checks replay sheet names against the package before activation.
        await Invalid(Ops(new RestructureOperation("insertRows", sheet: "Missing", row: 1)), "unknown sheet refused before activation");
        await Invalid(Ops(new RestructureOperation("renameSheet", sheet: "Data", name: "Facts"), new("insertRows", sheet: "Data", row: 1)), "old name invalid after rename in the same sequence");
        await Invalid(Ops(new RestructureOperation("renameSheet", sheet: "Data", name: "summary")), "case-insensitive rename clash refused");
        await Invalid(Ops(new RestructureOperation("deleteSheet", sheet: "Data"), new("deleteSheet", sheet: "Summary")), "deleting the last visible sheet refused");
        await Invalid(Ops(new RestructureOperation("addSheet", name: "Data")), "duplicate added sheet name refused");
        Check(!NativeRunning(tools) && !File.Exists(output) && Revision(source) == revision, "invalid operations publish nothing, leave the source unchanged and never start Excel");
    }

    static async Task Refusals(Tools tools, string directory, bool office)
    {
        string source = Path.Combine(directory, "refusal-base.xlsx");
        Data(await tools.CreateWorkbook(source, PlainBook()));
        var insert = Ops(new RestructureOperation("insertRows", sheet: "Data", row: 2));

        async Task Refused(string name, Action<string> modify, string code, string label)
        {
            string path = Path.Combine(directory, name + ".xlsx");
            File.Copy(source, path);
            modify(path);
            string output = Path.Combine(directory, name + "-out.xlsx");
            Error(await tools.RestructureWorkbook(path, output, Revision(path), insert), code, label);
            Check(!File.Exists(output) && !NativeRunning(tools), label + " occurs before Excel activation");
        }

        await Refused("xlm", p => Put(p, "xl/macrosheets/sheet1.xml", "<macrosheet/>"), "unsupported_native_content", "XLM macro sheet refused");
        await Refused("vba", p => Put(p, "xl/vbaProject.bin", "synthetic"), "unsupported_native_content", "VBA project refused");
        await Refused("connections", p => Put(p, "xl/connections.xml", "<connections xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'/>"), "unsupported_native_content", "data connection refused");
        await Refused("external-link", p => Put(p, "xl/externalLinks/externalLink1.xml", "<externalLink xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'/>"), "unsupported_native_content", "external workbook link part refused");
        await Refused("embedded", p => Put(p, "xl/embeddings/oleObject1.bin", "synthetic"), "unsupported_native_content", "embedded object refused");
        await Refused("cell-info", p =>
        {
            string part = SheetPart(p, "Summary");
            Put(p, part, Text(p, part).Replace("</sheetData>", "<row r=\"9\"><c r=\"A9\"><f>CELL(\"filename\")</f></c></row></sheetData>"));
        }, "unsupported_path_formula", "path-sensitive CELL formula refused");
        await Refused("workbook-protection", p =>
            Put(p, "xl/workbook.xml", Text(p, "xl/workbook.xml").Replace("<sheets>", "<workbookProtection lockStructure=\"1\"/><sheets>")),
            "unsupported_protection", "workbook structure protection refused");
        await Refused("sheet-protection", p =>
        {
            string part = SheetPart(p, "Data");
            Put(p, part, Text(p, part).Replace("</sheetData>", "</sheetData><sheetProtection sheet=\"1\"/>"));
        }, "unsupported_protection", "protected target worksheet refused");

        // Publication preconditions are checked before the native stage.
        string revision = Revision(source);
        Error(await tools.RestructureWorkbook(source, Path.Combine(directory, "stale.xlsx"), "sha256:stale", insert), "stale_revision", "stale expectedRevision refused");
        Error(await tools.RestructureWorkbook(source, source, revision, insert), "overwrite_required", "same-copy restructure requires overwrite=true");
        Error(await tools.RestructureWorkbook(source, Path.Combine(directory, "other.xlsx"), revision, insert, overwrite: true), "invalid_input", "overwrite with a distinct output refused");
        string existing = Path.Combine(directory, "existing.xlsx");
        File.Copy(source, existing);
        Error(await tools.RestructureWorkbook(source, existing, revision, insert), "output_exists", "existing output never replaced");
        Check(Revision(existing) == revision && Revision(source) == revision && !NativeRunning(tools), "publication preconditions keep files unchanged without Excel activation");
        if (!office)
        {
            Error(await tools.RestructureWorkbook(source, Path.Combine(directory, "disabled.xlsx"), revision, insert), "backend_unavailable", "valid request reaches the native stage only after preflight");
            Check(!File.Exists(Path.Combine(directory, "disabled.xlsx")), "unavailable backend publishes nothing");
        }
    }

    static async Task FakeWorker(FilePolicy policy, string directory)
    {
        string source = Path.Combine(directory, "fake-source.xlsx");
        using (var tools = new Tools(policy)) Data(await tools.CreateWorkbook(source, PlainBook()));
        string original = Revision(source);
        var insert = Ops(new RestructureOperation("insertRows", sheet: "Data", row: 2));
        foreach (string mode in new[] { "timeout", "busy", "crash" })
        {
            using var native = new NativeExcel(policy, timeout: TimeSpan.FromMilliseconds(mode == "timeout" ? 1000 : 10_000), fake: mode);
            using var writes = new DocumentWrites(policy, native);
            string output = Path.Combine(directory, "fake-" + mode + ".xlsx");
            string code = mode switch { "timeout" => "native_timeout", "busy" => "office_busy", _ => "worker_protocol_failed" };
            await Failure(() => writes.Write(output, ".xlsx", source, original, false, default,
                async (snapshot, staged) => await native.RestructureAsync(snapshot!, staged, insert, default)), code, "controlled " + mode + " restructure fault");
            Check(!File.Exists(output) && Revision(source) == original && native.WorkerPid is null, mode + " fault publishes nothing and discards the worker");
        }
        Check(Directory.GetDirectories(directory, ".folira-*").Length == 0 && !Office.NativeQuarantined, "fake faults leave no staging directories or quarantine");
        // The fake worker leaves the copy unchanged; this exercises same-copy publication.
        using (var native = new NativeExcel(policy, fake: "ok"))
        using (var writes = new DocumentWrites(policy, native))
        {
            string working = Path.Combine(directory, "fake-working.xlsx");
            File.Copy(source, working);
            var result = JsonSerializer.SerializeToElement(await writes.Write(working, ".xlsx", working, original, true, default,
                async (snapshot, staged) => await native.RestructureAsync(snapshot!, staged, insert, default)));
            string checkpoint = result.GetProperty("checkpoint").GetProperty("path").GetString()!;
            Check(Revision(checkpoint) == original && File.Exists(working), "same-copy restructure pipeline retains an exact checkpoint");
            await native.CloseAsync();
        }
    }

    static async Task Protocol(string directory)
    {
        var start = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions
        {
            Name = "Folira restructure test",
            Command = start.FileName,
            Arguments = start.ArgumentList.ToArray(),
            EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" },
            ShutdownTimeout = TimeSpan.FromSeconds(10)
        }));
        var tool = (await client.ListToolsAsync()).Single(t => t.Name == "restructure_workbook");
        string schema = tool.JsonSchema.GetRawText();
        Check(schema.Contains("operations") && schema.Contains("expectedRevision") && schema.Contains("overwrite"), "official SDK discovers the restructure_workbook schema");
        string source = Path.Combine(directory, "validation.xlsx");
        var response = await client.CallToolAsync("restructure_workbook", new Dictionary<string, object?>
        {
            ["path"] = source,
            ["outputPath"] = Path.Combine(directory, "protocol-out.xlsx"),
            ["expectedRevision"] = Revision(source),
            ["operations"] = new object[] { new { type = "insertRows", sheet = "Data" } }
        });
        Error(response, "invalid_operation", "official SDK binds structured operations and reports validation errors");
    }

    // Native fixtures: formulas require Excel recalculation at creation, so they are built
    // only with --office.
    static WorkbookInput FormulaBook() => new([
        new("Data", [
            new("A1", text: "Key"), new("B1", text: "Amount"), new("D1", text: "Double"),
            new("A2", text: "ITEM-1"), new("B2", number: 10), new("D2", formula: "B2*2"),
            new("A3", text: "ITEM-2"), new("B3", number: 20), new("D3", formula: "B3*2"),
            new("A4", text: "ITEM-3"), new("B4", number: 30), new("D4", formula: "B4*2"),
            new("A5", text: "ITEM-4"), new("B5", number: 40), new("D5", formula: "B5*2")],
            tables: [new("Items", "A1:B5")]),
        new("Summary", [
            new("A1", text: "Total"), new("B1", formula: "SUM(Data!B2:B5)"),
            new("A2", text: "Second"), new("B2", formula: "Data!B3"),
            new("A3", text: "Last"), new("B3", formula: "Data!B5"),
            new("A4", text: "Named"), new("B4", formula: "SUM(Data!$B$2:$B$5)"),
            new("A5", text: "Existing error"), new("B5", formula: "1/0"),
            new("A6", text: "Merged title")])]);

    static async Task<string> NativeFixture(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "native-source.xlsx");
        Data(await tools.CreateWorkbook(path, FormulaBook()));
        // Add a defined name and point one formula at it; Excel must adjust both.
        Put(path, "xl/workbook.xml", Text(path, "xl/workbook.xml").Replace("</sheets>", "</sheets><definedNames><definedName name=\"TotalAmount\">Data!$B$2:$B$5</definedName></definedNames>"));
        string part = SheetPart(path, "Summary");
        Put(path, part, Text(path, part).Replace("SUM(Data!$B$2:$B$5)", "SUM(TotalAmount)"));
        return path;
    }

    static string DefinedName(string path, string name)
    {
        var workbook = XDocument.Parse(Text(path, "xl/workbook.xml"));
        return workbook.Descendants(ReadingPackage.S + "definedName").Single(e => (string?)e.Attribute("name") == name).Value;
    }

    static string TableRef(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        var entry = zip.Entries.Single(e => e.FullName.StartsWith("xl/tables/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal));
        using var stream = entry.Open();
        return (string)XDocument.Load(stream).Root!.Attribute("ref")!;
    }

    static async Task Native(FilePolicy policy, string directory)
    {
        var identities = new List<OwnedIdentity>();
        JsonElement Restructured(JsonElement data)
        {
            var native = data.GetProperty("restructure");
            identities.Add(native.GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!);
            return native;
        }
        var evidence = new List<object>();
        using (var tools = new Tools(policy))
        {
            string source = await NativeFixture(tools, directory);
            string revision = Revision(source);

            // Row insertion inside referenced ranges: formulas, names and tables expand.
            string inserted = Path.Combine(directory, "rows-inserted.xlsx");
            var clock = Stopwatch.StartNew();
            var insertData = Data(await tools.RestructureWorkbook(source, inserted, revision, Ops(new RestructureOperation("insertRows", sheet: "Data", row: 3, count: 2))));
            evidence.Add(new { test = "insertRows", totalMs = clock.Elapsed.TotalMilliseconds, result = insertData });
            var insert = Restructured(insertData);
            var summary = Cells(inserted, "Summary", "B1:B5");
            Check(summary["B1"].Formula == "SUM(Data!B2:B7)" && summary["B1"].Value == "100", "row insert expands a cross-sheet SUM range");
            Check(summary["B2"].Formula == "Data!B5" && summary["B2"].Value == "20" && summary["B3"].Formula == "Data!B7", "row insert shifts cross-sheet references");
            Check(DefinedName(inserted, "TotalAmount") == "Data!$B$2:$B$7" && summary["B4"].Value == "100", "row insert adjusts a defined name");
            Check(TableRef(inserted) == "A1:B7", "row insert expands the table");
            Check(Cells(inserted, "Data", "D7")["D7"].Formula == "B7*2", "row insert shifts same-sheet formulas");
            Check(insert.GetProperty("baselineFormulaErrorCount").GetInt64() == 1 && insert.GetProperty("introducedFormulaErrorCount").GetInt64() == 0, "pre-existing error is not reported as introduced");
            var existing = insert.GetProperty("formulaErrors").EnumerateArray().Single();
            Check(existing.GetProperty("address").GetString() == "B5" && existing.GetProperty("error").GetString() == "#DIV/0!" && !existing.GetProperty("introduced").GetBoolean(), "pre-existing error location and classification");
            Check(insertData.GetProperty("calculation").GetString() == "fresh" && !insertData.TryGetProperty("preservation", out _) && Revision(source) == revision, "result marks the recalculated output as fresh (normalization is documented); source unchanged");

            // Deleting a referenced row introduces #REF! with its location.
            string deleted = Path.Combine(directory, "row-deleted.xlsx");
            var deleteData = Data(await tools.RestructureWorkbook(source, deleted, revision, Ops(new RestructureOperation("deleteRows", sheet: "Data", row: 3))));
            evidence.Add(new { test = "deleteRows", result = deleteData });
            var delete = Restructured(deleteData);
            var refError = delete.GetProperty("formulaErrors").EnumerateArray().First();
            Check(delete.GetProperty("introducedFormulaErrorCount").GetInt64() == 1 && refError.GetProperty("sheet").GetString() == "Summary" && refError.GetProperty("address").GetString() == "B2" && refError.GetProperty("error").GetString() == "#REF!" && refError.GetProperty("introduced").GetBoolean(), "deleted referenced row reports an introduced #REF! with its location");
            Check(refError.GetProperty("formula").GetString()!.Contains("#REF!") && delete.GetProperty("formulaErrorCount").GetInt64() == 2, "introduced error lists its formula; total includes the pre-existing error");
            var afterDelete = Cells(deleted, "Summary", "B1:B3");
            Check(afterDelete["B1"].Formula == "SUM(Data!B2:B4)" && afterDelete["B1"].Value == "80" && afterDelete["B3"].Formula == "Data!B4", "row delete shrinks ranges and shifts references");

            // Sheet operations in one ordered sequence; rename updates cross-sheet formulas.
            string renamed = Path.Combine(directory, "sheets.xlsx");
            var sheetData = Data(await tools.RestructureWorkbook(source, renamed, revision, Ops(
                new("renameSheet", sheet: "Data", name: "Facts"),
                new("addSheet", name: "Notes", after: "Summary"),
                new("moveSheet", sheet: "Notes", before: "Facts"),
                new("addSheet", name: "Scratch"),
                new("deleteSheet", sheet: "Scratch"))));
            var sheetOps = Restructured(sheetData);
            var order = sheetOps.GetProperty("sheets").EnumerateArray().Select(s => s.GetProperty("name").GetString()).ToArray();
            Check(order.SequenceEqual(["Notes", "Facts", "Summary"]), "add/move/delete sheets produce the requested order");
            var afterRename = Cells(renamed, "Summary", "B1:B4");
            Check(afterRename["B1"].Formula == "SUM(Facts!B2:B5)" && afterRename["B2"].Formula == "Facts!B3" && afterRename["B4"].Value == "100", "sheet rename updates cross-sheet formulas");
            Check(DefinedName(renamed, "TotalAmount") == "Facts!$B$2:$B$5" && sheetOps.GetProperty("introducedFormulaErrorCount").GetInt64() == 0, "sheet rename updates defined names without introduced errors");

            // Column insertion shifts references across sheets.
            string columns = Path.Combine(directory, "columns.xlsx");
            Restructured(Data(await tools.RestructureWorkbook(source, columns, revision, Ops(new RestructureOperation("insertColumns", sheet: "Data", column: 2)))));
            Check(Cells(columns, "Summary", "B1")["B1"].Formula == "SUM(Data!C2:C5)" && Cells(columns, "Data", "E2")["E2"].Formula == "C2*2", "column insert shifts references");

            // Merge, refused merge and unmerge.
            string merged = Path.Combine(directory, "merged.xlsx");
            Restructured(Data(await tools.RestructureWorkbook(source, merged, revision, Ops(new RestructureOperation("mergeCells", sheet: "Summary", range: "A6:C6")))));
            Check(Text(merged, SheetPart(merged, "Summary")).Contains("<mergeCell ref=\"A6:C6\"/>"), "merge creates the merged area");
            string discard = Path.Combine(directory, "merge-discard.xlsx");
            Error(await tools.RestructureWorkbook(source, discard, revision, Ops(new RestructureOperation("mergeCells", sheet: "Summary", range: "A1:B1"))), "restructure_refused", "merge that would discard values refused");
            Check(!File.Exists(discard), "refused merge publishes nothing");
            string unmerged = Path.Combine(directory, "unmerged.xlsx");
            Restructured(Data(await tools.RestructureWorkbook(merged, unmerged, Revision(merged), Ops(new RestructureOperation("unmergeCells", sheet: "Summary", range: "A6:C6")))));
            Check(!Text(unmerged, SheetPart(unmerged, "Summary")).Contains("<mergeCell "), "unmerge removes the merged area");

            // AutoFit: a wrapped three-line cell grows its row, long text widens its column,
            // and rows holding merged cells are reported because Excel does not fit them.
            string fitSource = Path.Combine(directory, "autofit-source.xlsx");
            Data(await tools.CreateWorkbook(fitSource, new([new("Data", [
                new("A1", text: "line one\nline two\nline three", style: new(wrap: true)),
                new("C1", text: "a much longer text than the default column width can show", style: new(wrap: false)),
                new("A5", text: "merged\nand\nwrapped", style: new(wrap: true))])], preset: "plain")));
            string fitted = Path.Combine(directory, "autofit.xlsx");
            var fit = Restructured(Data(await tools.RestructureWorkbook(fitSource, fitted, Revision(fitSource), Ops(
                new("autoFitRows", sheet: "Data", row: 1),
                new("autoFitColumns", sheet: "Data", column: 3),
                new("mergeCells", sheet: "Data", range: "A5:B5"),
                new("autoFitRows", sheet: "Data", row: 5)))));
            var fitSheet = XDocument.Parse(Text(fitted, SheetPart(fitted, "Data")));
            double Height(string row) => double.Parse((string?)fitSheet.Descendants(ReadingPackage.S + "row").Single(r => (string?)r.Attribute("r") == row).Attribute("ht") ?? "0", System.Globalization.CultureInfo.InvariantCulture);
            double width = double.Parse((string?)fitSheet.Descendants(ReadingPackage.S + "col").Single(c => (string?)c.Attribute("min") == "3").Attribute("width") ?? "0", System.Globalization.CultureInfo.InvariantCulture);
            Check(Height("1") >= 35, $"autoFitRows grows a wrapped three-line row ({Height("1")} points)");
            Check(width >= 30, $"autoFitColumns widens a column to its long text ({width} characters)");
            var fitNotes = fit.GetProperty("notes").EnumerateArray().ToArray();
            Check(fitNotes.Length == 1 && fitNotes[0].GetProperty("operationIndex").GetInt32() == 3 && fitNotes[0].GetProperty("code").GetString() == "merged_cells_not_fitted",
                "AutoFit over merged cells is reported, AutoFit without merged cells is not");
            evidence.Add(new { test = "autoFit", row1Height = Height("1"), row5Height = Height("5"), column3Width = width, notes = fit.GetProperty("notes") });

            // An ordinary Excel refusal discards the copy but keeps the owned worker usable.
            string edge = Path.Combine(directory, "edge.xlsx");
            Data(await tools.CreateWorkbook(edge, new([new("Data", [new("A1", text: "Top"), new("A1048576", text: "Bottom")])])));
            string edgeOut = Path.Combine(directory, "edge-out.xlsx");
            Error(await tools.RestructureWorkbook(edge, edgeOut, Revision(edge), Ops(new RestructureOperation("insertRows", sheet: "Data", row: 2))), "restructure_refused", "Excel refusal to push data off the sheet is reported");
            Check(!File.Exists(edgeOut) && NativeRunning(tools), "refused operation publishes nothing and keeps the owned worker");

            // Two cached read snapshots: restructuring evicts one to keep the worker bound.
            Data(await tools.ReadNativeRange(source, "Data", "A1:B2"));
            Data(await tools.ReadNativeRange(inserted, "Data", "A1:B2"));

            // Same-copy revision with checkpoint, then stale revision.
            string working = Path.Combine(directory, "working.xlsx");
            Data(await tools.CreateWorkingCopy(source, working, revision));
            var revised = Data(await tools.RestructureWorkbook(working, working, revision, Ops(new RestructureOperation("insertRows", sheet: "Data", row: 2)), overwrite: true));
            Restructured(revised);
            string checkpoint = revised.GetProperty("checkpoint").GetProperty("path").GetString()!;
            Check(Revision(checkpoint) == revision && Revision(working) == revised.GetProperty("output").GetProperty("revision").GetString() && Revision(working) != revision, "same-copy restructure retains an exact checkpoint");
            int cached = JsonSerializer.SerializeToElement(tools.GetCapabilities()).GetProperty("data").GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32();
            Check(cached == 1, "restructure with two cached snapshots evicts one and succeeds");
            Error(await tools.RestructureWorkbook(working, working, revision, Ops(new RestructureOperation("insertRows", sheet: "Data", row: 2)), overwrite: true), "stale_revision", "stale same-copy revision refused");

            // The targeted OpenXML editor accepts the Excel-saved package (excel-edit-test covers more).
            string followUp = Path.Combine(directory, "edited-after-restructure.xlsx");
            Data(await tools.EditWorkbook(inserted, followUp, Revision(inserted), new([new("Data", [new("A2", text: "EDITED")])])));
            Check(Cells(followUp, "Data", "A2")["A2"].Value == "EDITED" && Cells(followUp, "Summary", "B1")["B1"].Value == "100", "edit_workbook accepts and recalculates a restructured (Excel-saved) output");

            var close = Data(await tools.CloseNativeSession());
            Check(close.GetProperty("lastCleanup").GetString() == "graceful" && identities.All(i => i.Exited()), "explicit close leaves no owned Excel behind");
        }

        // Idle shutdown after a restructure, with a short configured deadline.
        string idleSource = Path.Combine(directory, "idle-source.xlsx");
        using (var tools = new Tools(policy)) Data(await tools.CreateWorkbook(idleSource, PlainBook()));
        using (var native = new NativeExcel(policy, idle: TimeSpan.FromSeconds(2)))
        using (var writes = new DocumentWrites(policy, native))
        {
            JsonElement result = default;
            await writes.Write(Path.Combine(directory, "idle-out.xlsx"), ".xlsx", idleSource, Revision(idleSource), false, default,
                async (snapshot, staged) => result = await native.RestructureAsync(snapshot!, staged, Ops(new RestructureOperation("insertRows", sheet: "Data", row: 2)), default));
            var identity = result.GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!;
            var wait = Stopwatch.StartNew();
            while (native.WorkerPid is not null && wait.Elapsed < TimeSpan.FromSeconds(20)) await Task.Delay(250);
            Check(native.WorkerPid is null && identity.Exited() && JsonSerializer.SerializeToElement(native.State).GetProperty("lastCleanup").GetString() == "graceful", "idle shutdown after restructure leaves no owned Excel behind");
        }
        Check(Directory.GetDirectories(directory, ".folira-*").Length == 0 && !policy.InternalDirectories.Any() && !Office.NativeQuarantined, "no retained staging directories, snapshots or quarantine after native restructure tests");
        await File.WriteAllTextAsync(Path.Combine(directory, "restructure-evidence.json"), JsonSerializer.Serialize(evidence, Program.Json));
    }
}
