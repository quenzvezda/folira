using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class WritingVerification
{
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static JsonElement Data(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true) throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }
    static JsonElement Error(CallToolResult result, string code)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        Check(result.IsError == true && doc.RootElement.GetProperty("error").GetProperty("code").GetString() == code, "structured " + code);
        return doc.RootElement.TryGetProperty("data", out var data) ? data.Clone() : default;
    }
    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();
    static XDocument Part(string path, string name) { using var zip = ReadingPackage.Open(path); return ReadingPackage.Load(zip, name); }
    static void Modify(string path, string name, Func<XDocument, XDocument> change)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update); XDocument xml; using (var input = zip.GetEntry(name)!.Open()) { using var reader = ReadingPackage.Reader(input); xml = XDocument.Load(reader); }
        zip.GetEntry(name)!.Delete(); using var output = zip.CreateEntry(name).Open(); change(xml).Save(output);
    }
    static WorkbookInput Book(bool formula = false) => new([new("Data", [new("A1", text: "Key"), new("B1", text: "Amount"), new("C1", text: "Double"), new("A2", text: "ITEM-001"), new("B2", number: 12.5, style: new(numberFormat: "0.00", font: "Calibri", fontSize: 12, bold: true, fontColor: "17365D", fill: "FFF2CC", border: "thin", horizontal: "right", wrap: true)), formula ? new("C2", formula: "B2*2") : new("C2", number: 25), new("A3", text: "ITEM-002"), new("B3", number: 20), new("C3", number: 40)], [new(1, 22), new(2, 14), new(3, 14)], freezeRows: 1, tables: [new("Items", "A1:C3")])]);
    public static async Task RunAsync(string directory, bool office)
    {
        Directory.CreateDirectory(directory);
        string x = Path.Combine(directory, "created.xlsx"), w = Path.Combine(directory, "created.docx"), image = Path.Combine(directory, "pixel.png");
        ColorFixture(image);
        using var tools = new Tools(new FilePolicy([directory]));
        var created = Data(await tools.CreateWorkbook(x, Book())); string original = Revision(x);
        Check(created.GetProperty("output").GetProperty("revision").GetString() == original, "created workbook verified revision");
        var sheet = Part(x, "xl/worksheets/sheet1.xml"); var s = ReadingPackage.S;
        Check(sheet.Descendants(s + "pane").Single().Attribute("state")!.Value == "frozen" && sheet.Descendants(s + "col").First().Attribute("width")!.Value == "22", "freeze panes and widths authored");
        Check(Part(x, "xl/tables/table1.xml").Root!.Attribute("ref")!.Value == "A1:C3", "structured table authored");
        var styles = Part(x, "xl/styles.xml");
        Check(styles.Descendants(s + "numFmt").Any(e => (string?)e.Attribute("formatCode") == "0.00") && styles.Descendants(s + "fgColor").Any(e => (string?)e.Attribute("rgb") == "FFFFF2CC") && styles.Descendants(s + "right").Any(e => (string?)e.Attribute("style") == "thin"), "number formats, fill and borders authored");
        Check(styles.Descendants(s + "alignment").Any(e => (string?)e.Attribute("horizontal") == "right") && styles.Descendants(s + "sz").Any(e => (string?)e.Attribute("val") == "12"), "font and alignment authored");
        Error(await tools.CreateWorkbook(x, Book()), "output_exists");
        string copy = Path.Combine(directory, "working.xlsx");
        Data(await tools.CreateWorkingCopy(x, copy, original)); Check(Revision(copy) == original && Revision(x) == original, "byte-identical working copy leaves source unchanged");
        var changes = new WorkbookInput([new("Data", [new("B2", number: 15)])]);
        string distinct = Path.Combine(directory, "distinct.xlsx");
        Data(await tools.EditWorkbook(copy, distinct, original, changes)); Check(Revision(copy) == original && Revision(x) == original, "default distinct edit preserves source and working copy");
        Error(await tools.EditWorkbook(copy, copy, original, changes), "overwrite_required");
        Error(await tools.EditWorkbook(copy, copy, "sha256:stale", changes, true), "stale_revision");
        var revised = Data(await tools.EditWorkbook(copy, copy, original, changes, true));
        string checkpoint = revised.GetProperty("checkpoint").GetProperty("path").GetString()!;
        Check(Revision(checkpoint) == original && Revision(copy) != original && Revision(x) == original, "same-copy edit retains exact prior checkpoint and unchanged original");
        string secondRevision = Revision(copy);
        Data(await tools.EditWorkbook(copy, copy, secondRevision, new([new("Data", [new("A2", text: "REVIEWED")])]), true));
        Check(Data(tools.ReadRanges(copy, [new("Data", "A2")], format: "compact")).GetProperty("result").GetProperty("items")[0].GetProperty("cell").GetProperty("Value").GetString() == "REVIEWED", "review/revise continues on same working path");
        Error(await tools.EditWorkbook(copy, copy, secondRevision, changes, true), "stale_revision");
        // Template bytes/styles/other sheets survive targeted input; source never changes.
        string template = Path.Combine(directory, "from-template.xlsx");
        Data(await tools.CreateWorkbook(template, new([new("Data", [new("A2", text: "TEMPLATE")])]), x, original));
        Check(Part(template, "xl/tables/table1.xml").ToString() == Part(x, "xl/tables/table1.xml").ToString() && Revision(x) == original, "reusable workbook template retains supported table part");
        string inherited = Path.Combine(directory, "inherited.xlsx"); File.Copy(x, inherited);
        Modify(inherited, "xl/worksheets/sheet1.xml", xml => { var c = xml.Descendants(s + "c").Single(c => (string?)c.Attribute("r") == "B2"); string style = (string)c.Attribute("s")!; c.Attribute("s")!.Remove(); c.Parent!.SetAttributeValue("s", style); c.Parent.SetAttributeValue("customFormat", 1); return xml; });
        string inheritedOut = Path.Combine(directory, "inherited-value.xlsx");
        Data(await tools.EditWorkbook(inherited, inheritedOut, Revision(inherited), changes));
        Check(Part(inheritedOut, "xl/worksheets/sheet1.xml").Descendants(s + "c").Single(c => (string?)c.Attribute("r") == "B2").Attribute("s") is null, "value-only edit preserves row style inheritance");
        Error(await tools.EditWorkbook(inherited, Path.Combine(directory, "inherited-style.xlsx"), Revision(inherited), new([new("Data", [new("B2", style: new(numberFormat: "0.000"))])])), "unsupported_edit");
        string columnSource = Path.Combine(directory, "column-source.xlsx"); File.Copy(x, columnSource);
        Modify(columnSource, "xl/worksheets/sheet1.xml", xml => { var col = xml.Descendants(s + "col").First(); col.SetAttributeValue("hidden", 1); col.SetAttributeValue("style", 1); col.SetAttributeValue("outlineLevel", 1); return xml; });
        string columnOutput = Path.Combine(directory, "column-output.xlsx"); Data(await tools.EditWorkbook(columnSource, columnOutput, Revision(columnSource), new([new("Data", [], columns: [new(1, 25)])])));
        var changedColumn = Part(columnOutput, "xl/worksheets/sheet1.xml").Descendants(s + "col").First();
        Check((string?)changedColumn.Attribute("width") == "25" && (string?)changedColumn.Attribute("hidden") == "1" && (string?)changedColumn.Attribute("style") == "1" && (string?)changedColumn.Attribute("outlineLevel") == "1", "width-only edit preserves column style/visibility/outline attributes");
        string unsafeX = Path.Combine(directory, "unsupported.xlsx"); File.Copy(x, unsafeX);
        // Charts and other inert parts are carried (excel-edit-test); macro projects stay refused.
        using (var zip = ZipFile.Open(unsafeX, ZipArchiveMode.Update)) { using var stream = zip.CreateEntry("xl/vbaProject.bin").Open(); stream.Write("synthetic"u8); }
        string refused = Path.Combine(directory, "refused.xlsx"); Error(await tools.EditWorkbook(unsafeX, refused, Revision(unsafeX), changes), "unsupported_edit"); Check(!File.Exists(refused), "macro project part refuses transformation before output");
        string copiedUnsupported = Path.Combine(directory, "unsupported-copy.xlsx"); Data(await tools.CreateWorkingCopy(unsafeX, copiedUnsupported, Revision(unsafeX))); Check(Revision(copiedUnsupported) == Revision(unsafeX), "unknown features preserved in exact working copy");
        string shared = Path.Combine(directory, "shared.xlsx"); File.Copy(x, shared); Modify(shared, "xl/worksheets/sheet1.xml", xml => { xml.Descendants(s + "c").First(e => (string?)e.Attribute("r") == "C2").Add(new XElement(s + "f", new XAttribute("t", "shared"), new XAttribute("si", 0), "B2*2")); return xml; });
        Error(await tools.EditWorkbook(shared, Path.Combine(directory, "shared-refused.xlsx"), Revision(shared), changes), "unsupported_edit");
        string normalizedFormula = Path.Combine(directory, "formula-normalization.xlsx");
        PackageWriter.Workbook(null, normalizedFormula, new([new("Data", [new("A1", formula: "=1+2"), new("A2", formula: "1+2"), new("A3", formula: "=IF(TRUE,\"=text\",\"No\")")])]), false);
        var normalized = Part(normalizedFormula, "xl/worksheets/sheet1.xml").Descendants(s + "f").Select(f => f.Value).ToArray();
        Check(normalized.SequenceEqual(new[] { "1+2", "1+2", "IF(TRUE,\"=text\",\"No\")" }), "optional leading equals canonicalized without changing formula string literals");
        foreach (string invalidFormula in new[] { "=", "==1+2", "" })
        {
            string invalidOutput = Path.Combine(directory, "invalid-formula-" + Guid.NewGuid().ToString("N") + ".xlsx");
            Error(await tools.CreateWorkbook(invalidOutput, new([new("Data", [new("A1", formula: invalidFormula)])])), "invalid_input");
            Check(!File.Exists(invalidOutput), "empty or repeated leading equals cannot publish output");
        }
        // An apparent function-case equivalence must never hide a changed string literal.
        string transferA = Path.Combine(directory, "transfer-original.xlsx"), transferB = Path.Combine(directory, "transfer-changed.xlsx");
        PackageWriter.Workbook(null, transferA, new([new("Data", [new("A1", formula: "IF(TRUE,\"Case\",\"No\")")])]), false); File.Copy(transferA, transferB);
        Modify(transferB, "xl/worksheets/sheet1.xml", xml => { xml.Descendants(s + "f").Single().Value = "IF(TRUE,\"case\",\"No\")"; xml.Descendants(s + "c").Single().Add(new XElement(s + "v", "case")); return xml; });
        bool caseRefused = false; try { PackageWriter.TransferCalculation(transferA, transferB); } catch (FoliraException e) when (e.Code == "unsupported_edit") { caseRefused = true; }
        Check(caseRefused, "cache transfer refuses changed string-literal case in formulas");
        // Directory guards must carry FILE_LIST_DIRECTORY access to deny rename.
        string ancestor = Path.Combine(directory, "guarded"); Directory.CreateDirectory(ancestor); string renamed = ancestor + "-renamed";
        using (var guard = PathGuard.Open(ancestor, true)) { bool blocked = false; try { Directory.Move(ancestor, renamed); } catch (IOException) { blocked = true; } Check(blocked, "held ancestor directory handle blocks rename substitution"); }
        Directory.Move(ancestor, renamed); Directory.Move(renamed, ancestor);
        using (var held = new RevisionTarget(copy, Revision(copy), new FileInfo(copy).Length))
        {
            bool writeBlocked = false, renameBlocked = false;
            try { using var stream = File.OpenWrite(copy); } catch (IOException) { writeBlocked = true; }
            try { File.Move(copy, copy + ".other"); } catch (IOException) { renameBlocked = true; }
            Check(writeBlocked && renameBlocked, "exclusive revision target blocks concurrent writer and rename");
        }
        using (var artifact = new ArtifactLease(new FilePolicy([directory])))
        {
            bool blocked = false; try { Directory.Move(artifact.DirectoryPath, artifact.DirectoryPath + "-moved"); } catch (IOException) { blocked = true; }
            Check(blocked, "held artifact directory blocks rename substitution");
        }
        // A concurrent edit immediately before commit must be caught by the exclusive hash.
        string race = Path.Combine(directory, "race.xlsx"); Data(await tools.CreateWorkingCopy(x, race, original));
        tools.Writes.BeforeCommit = destination => { if (destination == race) { using var stream = File.Open(destination, FileMode.Append); stream.WriteByte(0); } };
        Error(await tools.EditWorkbook(race, race, original, changes, true), "stale_revision"); tools.Writes.BeforeCommit = null;
        Check(Revision(x) == original, "late source change never modifies original source");
        // Failure after checkpoint leaves recoverable bytes; adversarial replacement is never overwritten.
        string fault = Path.Combine(directory, "fault.xlsx"); Data(await tools.CreateWorkingCopy(x, fault, original));
        tools.Writes.AfterCheckpoint = (destination, previous) => { File.WriteAllText(destination, "concurrent newcomer"); };
        var recovery = Error(await tools.EditWorkbook(fault, fault, original, changes, true), "write_recovery_required").GetProperty("recovery"); tools.Writes.AfterCheckpoint = null;
        string recoveryCheckpoint = recovery.GetProperty("checkpointPath").GetString()!;
        Check(Revision(recoveryCheckpoint) == original && File.ReadAllText(fault) == "concurrent newcomer" && File.Exists(recovery.GetProperty("stagedPath").GetString()!), "post-checkpoint failure retains exact old bytes and stage without replacing newcomer");
        string cancel = Path.Combine(directory, "cancel.xlsx"); Data(await tools.CreateWorkingCopy(x, cancel, original)); using var cts = new CancellationTokenSource(); tools.Writes.AfterCheckpoint = (_, _) => cts.Cancel();
        recovery = Error(await tools.EditWorkbook(cancel, cancel, original, changes, true, cts.Token), "write_recovery_required").GetProperty("recovery"); tools.Writes.AfterCheckpoint = null;
        Check(!File.Exists(cancel) && Revision(recovery.GetProperty("checkpointPath").GetString()!) == original, "cancel after checkpoint reports path gap and recoverable exact previous bytes");
        using var alreadyCancelled = new CancellationTokenSource(); alreadyCancelled.Cancel(); string preCancel = Path.Combine(directory, "pre-cancel.xlsx");
        Error(await tools.CreateWorkbook(preCancel, Book(), cancellationToken: alreadyCancelled.Token), "cancelled"); Check(!File.Exists(preCancel), "prewrite cancellation publishes no output");
        using (var closingTools = new Tools(new FilePolicy([directory])))
        {
            string closePath = Path.Combine(directory, "dispose-before-commit.xlsx"); closingTools.Writes.BeforeCommit = _ => closingTools.Dispose();
            Error(await closingTools.CreateWorkbook(closePath, Book()), "operation_failed"); Check(!File.Exists(closePath), "shutdown before publication cannot falsely report success or publish output");
            Error(await closingTools.CreateWorkbook(Path.Combine(directory, "post-dispose.xlsx"), Book()), "operation_failed");
        }
        using (var closingTools = new Tools(new FilePolicy([directory])))
        {
            string closePath = Path.Combine(directory, "dispose-after-checkpoint.xlsx"); Data(await closingTools.CreateWorkingCopy(x, closePath, original)); closingTools.Writes.AfterCheckpoint = (_, _) => closingTools.Dispose();
            var shutdownRecovery = Error(await closingTools.EditWorkbook(closePath, closePath, original, changes, true), "write_recovery_required").GetProperty("recovery");
            Check(!File.Exists(closePath) && Revision(shutdownRecovery.GetProperty("checkpointPath").GetString()!) == original && shutdownRecovery.GetProperty("preparedOutputRevision").GetString()!.StartsWith("sha256:"), "shutdown after checkpoint preserves recovery information and releases write gate safely");
        }
        var word = new WordInput([new("title", "Folira synthetic report"), new("heading", "Review status"), new("paragraph", "Synthetic data for creation and same-copy review.\nSecond line retained."), new("bullet", "Check source identity"), new("numbered", "Review working copy"), new("table", rows: [["Key", "Status"], ["ITEM-001", "Ready"]]), new("image", imagePath: image, expectedImageRevision: Revision(image), widthInches: .5, heightInches: .5)], header: "Synthetic report", footer: "Folira", pageNumbers: true);
        Data(await tools.CreateWord(w, word)); string wordRevision = Revision(w);
        var wordPart = Part(w, "word/document.xml"); var wn = ReadingPackage.W;
        Check(wordPart.Descendants(wn + "numPr").Count() == 2 && wordPart.Descendants(wn + "tbl").Count() == 1 && wordPart.Descendants(wn + "drawing").Count() == 1, "Word title, headings, lists, table and image authored");
        var bulletLevels = Part(w, "word/numbering.xml").Descendants(wn + "lvl").Where(l => (string?)l.Element(wn + "numFmt")?.Attribute(wn + "val") == "bullet").ToArray();
        Check(bulletLevels.Length == 6 && bulletLevels.All(l => (string?)l.Element(wn + "lvlText")?.Attribute(wn + "val") == "•"), "Word bullet levels use the bullet character U+2022");
        Check(Part(w, "word/footer1.xml").Descendants(wn + "fldSimple").Single().Attribute(wn + "instr")!.Value.Trim() == "PAGE" && wordPart.Descendants(wn + "pgMar").Single().Attribute(wn + "left")!.Value == "1440", "Word margins/header/footer and PAGE field authored");
        string wordCopy = Path.Combine(directory, "working.docx"); Data(await tools.CreateWorkingCopy(w, wordCopy, wordRevision));
        var revisedWord = Data(await tools.EditWord(wordCopy, wordCopy, wordRevision, [new("word/document.xml#body/block/3", new("paragraph", "Revised after review"))], true));
        Check(Revision(revisedWord.GetProperty("checkpoint").GetProperty("path").GetString()!) == wordRevision && Revision(w) == wordRevision && Data(tools.ReadWord(wordCopy)).ToString().Contains("Revised after review"), "Word source-copy-edit-review same-copy workflow preserves original");
        string wordTemplate = Path.Combine(directory, "word-template.docx"); Data(await tools.CreateWord(wordTemplate, new([new("paragraph", "Appended template content")]), w, wordRevision));
        Check(Part(wordTemplate, "word/document.xml").Descendants(wn + "drawing").Count() == 1 && Revision(w) == wordRevision, "Word template preserves supported image and original blocks");
        string layoutTemplate = Path.Combine(directory, "layout-template.docx");
        Data(await tools.CreateWord(layoutTemplate, new([new("paragraph", "Template body")], marginInches: 1.5, footer: "Preserved footer", pageNumbers: false)));
        string appended = Path.Combine(directory, "layout-appended.docx");
        Data(await tools.CreateWord(appended, new([new("heading", "Appended heading")]), layoutTemplate, Revision(layoutTemplate)));
        Check(Part(appended, "word/document.xml").Descendants(wn + "pgMar").Single().Attribute(wn + "left")!.Value == "2160" && Part(appended, "word/footer1.xml").ToString() == Part(layoutTemplate, "word/footer1.xml").ToString(), "omitted template layout and footer/page settings remain unchanged");
        string narrow = Path.Combine(directory, "narrow.docx"); Data(await tools.CreateWord(narrow, new([new("table", rows: [["Key", "Status"], ["ITEM-1", "Ready"]])], marginInches: 2)));
        Check((int)Part(narrow, "word/document.xml").Descendants(wn + "tblW").Single().Attribute(wn + "w")! <= 11906 - 5760, "Word table width respects requested margins");
        Error(await tools.CreateWord(Path.Combine(directory, "clipped-image.docx"), new([new("image", imagePath: image, expectedImageRevision: Revision(image), widthInches: 7, heightInches: 1)])), "invalid_input");
        string missingStyles = Path.Combine(directory, "missing-styles.docx"); File.Copy(layoutTemplate, missingStyles);
        Modify(missingStyles, "word/styles.xml", xml => { xml.Root!.Elements(wn + "style").Where(e => (string?)e.Attribute(wn + "styleId") == "Heading1").Remove(); return xml; });
        string withHeading = Path.Combine(directory, "with-heading.docx"); Data(await tools.EditWord(missingStyles, withHeading, Revision(missingStyles), [new("word/document.xml#body/block/1", new("heading", "Created missing style"))]));
        Check(Part(withHeading, "word/styles.xml").Descendants(wn + "style").Any(e => (string?)e.Attribute(wn + "styleId") == "Heading1"), "Word edit adds missing requested heading style");
        string unsafeW = Path.Combine(directory, "unsafe.docx"); File.Copy(w, unsafeW); Modify(unsafeW, "word/document.xml", xml => { xml.Root!.Element(wn + "body")!.AddFirst(new XElement(wn + "sdt")); return xml; });
        Error(await tools.EditWord(unsafeW, Path.Combine(directory, "refused.docx"), Revision(unsafeW), [new("word/document.xml#body/block/1", new("paragraph", "No"))]), "unsupported_edit");
        Error(await tools.CreateWord(Path.Combine(directory, "bad-image.docx"), new([new("image", imagePath: image, expectedImageRevision: "sha256:stale")])), "stale_revision");
        Error(await tools.CreateWorkbook(Path.Combine(directory, "oversize.xlsx"), new([new("Data", [new("A1", text: new string('x', 64001))])])), "invalid_input");
        Error(await tools.CreateWorkbook(Path.Combine(directory, "bad-style.xlsx"), new([new("Data", [new("A1", text: "x", style: new(fill: "invalid"))])])), "invalid_input");
        Error(await tools.CreateWorkbook(Path.Combine(Path.GetDirectoryName(directory)!, "outside.xlsx"), Book()), "out_of_root");
        string afterInvalid = Path.Combine(directory, "after-invalid.xlsx"); Data(await tools.CreateWorkbook(afterInvalid, new([new("Data", [new("A1", text: "write gate released")])]))); Check(File.Exists(afterInvalid), "invalid root request does not strand write gate");
        Error(await tools.EditWorkbook(x, Path.Combine(directory, "header-refused.xlsx"), original, new([new("Data", [new("A1", text: "Renamed")])])), "unsupported_edit");
        // Formula cache publication must be refused when native calculation is unavailable.
        string? priorDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE"); Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
        string noFormula = Path.Combine(directory, "no-office-formula.xlsx"); Error(await tools.CreateWorkbook(noFormula, Book(true)), "backend_unavailable"); Check(!File.Exists(noFormula), "unavailable recalculation cannot publish stale formula output"); Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", priorDisabled);
        await Protocol(directory);
        await CheckpointVerification.RunAsync(Path.Combine(directory, "checkpoints"));
        if (office)
        {
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "0");
            string formulaPath = Path.Combine(directory, "formula.xlsx"); Data(await tools.CreateWorkbook(formulaPath, Book(true)));
            var cell = Data(tools.ReadRanges(formulaPath, [new("Data", "C2")], format: "compact")).GetProperty("result").GetProperty("items")[0].GetProperty("cell");
            Check(cell.GetProperty("Formula").GetString() == "B2*2" && cell.GetProperty("Value").GetString() == "25", "native full recalculation caches created formula before publication");
            string formulaRevision = Revision(formulaPath);
            var updated = Data(await tools.EditWorkbook(formulaPath, formulaPath, formulaRevision, new([new("Data", [new("B2", number: 18)])]), true));
            cell = Data(tools.ReadRanges(formulaPath, [new("Data", "C2")], format: "compact")).GetProperty("result").GetProperty("items")[0].GetProperty("cell");
            Check(cell.GetProperty("Value").GetString() == "36" && Revision(updated.GetProperty("checkpoint").GetProperty("path").GetString()!) == formulaRevision, "cache-transplanted workbook revises and recalculates same copy with checkpoint");
            string typesPath = Path.Combine(directory, "formula-types.xlsx");
            Data(await tools.CreateWorkbook(typesPath, new([new("Data", [new("A1", formula: "=1+2"), new("A2", formula: "IF(TRUE,\"Ready\",\"No\")"), new("A3", formula: "1=1"), new("A4", formula: "1/0")])])));
            var types = Data(tools.ReadRanges(typesPath, [new("Data", "A1:A4")], format: "compact")).GetProperty("result").GetProperty("items").EnumerateArray().Select(i => i.GetProperty("cell")).ToArray();
            Check(types[0].GetProperty("Value").GetString() == "3" && types[1].GetProperty("Value").GetString() == "Ready" && types[2].GetProperty("Value").GetString() == "true" && types[3].GetProperty("Value").GetString() == "#DIV/0!", "native optional-equals numeric/string/boolean/error caches transplanted with type semantics");
            Data(await tools.CloseNativeSession());
            foreach (var path in new[] { x, w })
            {
                string before = Revision(path);
                var rendered = path == x
                    ? await tools.RenderRange(path, "Data", "A1:C3", expectedRevision: before)
                    : await tools.RenderPages(path, [1], expectedRevision: before);
                string artifactId = Data(rendered).GetProperty("artifacts")[0].GetProperty("id").GetString()!;
                var artifact = await tools.GetRenderArtifact(artifactId, before); Data(artifact);
                var png = artifact.Content.OfType<ImageContentBlock>().Single().DecodedData.ToArray(); Check(png.Length > 1000, "native application accepts and renders generated " + Path.GetExtension(path));
                File.WriteAllBytes(Path.Combine(directory, Path.GetExtension(path)[1..] + "-creation.png"), png); Check(Revision(path) == before, "render preserves generated source " + Path.GetExtension(path));
            }
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", priorDisabled);
        }
        else Console.WriteLine("SKIP: real Office recalculation/visual creation smoke (use --office).");
        Check(Revision(x) == original && Revision(w) == wordRevision, "all source document hashes unchanged");
        Console.WriteLine("M4 writing verification complete; synthetic local/official SDK evidence, no product-client or clean-host claim.");
    }
    internal static void WriteColorFixture(string path) => ColorFixture(path);
    static void ColorFixture(string path)
    {
        // Tiny deterministic PNG without a graphics dependency; colored bands make
        // successful Word embedding visible in the native smoke image.
        using var stream = new FileStream(path, FileMode.CreateNew);
        stream.Write(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 });
        void Chunk(string type, byte[] data)
        {
            byte[] name = System.Text.Encoding.ASCII.GetBytes(type);
            void U32(uint n) { Span<byte> bytes = stackalloc byte[4]; System.Buffers.Binary.BinaryPrimitives.WriteUInt32BigEndian(bytes, n); stream.Write(bytes); }
            U32((uint)data.Length); stream.Write(name); stream.Write(data);
            uint crc = 0xffffffff;
            foreach (byte b in name.Concat(data)) { crc ^= b; for (int k = 0; k < 8; k++) crc = (crc >> 1) ^ ((crc & 1) != 0 ? 0xedb88320u : 0); }
            U32(~crc);
        }
        byte[] header = new byte[13]; System.Buffers.Binary.BinaryPrimitives.WriteUInt32BigEndian(header.AsSpan(0, 4), 64); System.Buffers.Binary.BinaryPrimitives.WriteUInt32BigEndian(header.AsSpan(4, 4), 32); header[8] = 8; header[9] = 2; Chunk("IHDR", header);
        using var memory = new MemoryStream();
        using (var deflate = new ZLibStream(memory, CompressionLevel.Optimal, true))
            for (int y = 0; y < 32; y++) { deflate.WriteByte(0); for (int x = 0; x < 64; x++) deflate.Write(x < 21 ? new byte[] { 23, 54, 93 } : x < 43 ? new byte[] { 46, 139, 87 } : new byte[] { 255, 165, 0 }); }
        Chunk("IDAT", memory.ToArray()); Chunk("IEND", []);
    }
    static async Task Protocol(string directory)
    {
        var start = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira M4 test", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
        var list = await client.ListToolsAsync();
        Check(new[] { "create_workbook", "create_word", "create_working_copy", "edit_workbook", "edit_word" }.All(n => list.Any(t => t.Name == n)), "official SDK discovers all M4 tools");
        var tool = list.Single(t => t.Name == "create_workbook");
        Check(tool.JsonSchema.ToString().Contains("\"address\"") && tool.JsonSchema.ToString().Contains("\"fontColor\""), "structured workbook schema exposes usable lowercase cell/style fields");
        string x = Path.Combine(directory, "sdk.xlsx");
        var created = Data(await client.CallToolAsync("create_workbook", new Dictionary<string, object?> { ["outputPath"] = x, ["workbook"] = new { sheets = new[] { new { name = "Data", cells = new[] { new { address = "A1", text = "SDK" } } } }, preset = "compact" } }));
        string revision = created.GetProperty("output").GetProperty("revision").GetString()!;
        var revised = Data(await client.CallToolAsync("edit_workbook", new Dictionary<string, object?> { ["path"] = x, ["outputPath"] = x, ["expectedRevision"] = revision, ["overwrite"] = true, ["changes"] = new { sheets = new[] { new { name = "Data", cells = new[] { new { address = "A1", text = "Revised SDK" } } } } } }));
        Check(File.Exists(revised.GetProperty("checkpoint").GetProperty("path").GetString()!), "official SDK creates and revises same working copy with checkpoint");
        string w = Path.Combine(directory, "sdk.docx"); Data(await client.CallToolAsync("create_word", new Dictionary<string, object?> { ["outputPath"] = w, ["document"] = new { blocks = new[] { new { type = "title", text = "SDK report" }, new { type = "paragraph", text = "Structured Word input" } } } }));
        Check(Data(await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = w })).ToString().Contains("Structured Word input"), "official SDK Word creation/read round trip");
    }
}
