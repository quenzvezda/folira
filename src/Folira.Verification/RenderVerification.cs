using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class RenderVerification
{
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static JsonElement Data(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true) throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }
    static void Error(CallToolResult result, string code)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        Check(result.IsError == true && doc.RootElement.GetProperty("error").GetProperty("code").GetString() == code, "structured " + code);
    }
    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();
    static string Artifact(JsonElement data, int index = 0) => data.GetProperty("artifacts")[index].GetProperty("id").GetString()!;
    static async Task Save(Tools tools, JsonElement data, string output, int index = 0)
    {
        var response = await tools.GetRenderArtifact(Artifact(data, index)); Data(response);
        var bytes = response.Content.OfType<ImageContentBlock>().Single().DecodedData.ToArray();
        var metadata = data.GetProperty("artifacts")[index];
        Check(bytes.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }) && "sha256:" + Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant() == metadata.GetProperty("revision").GetString(), "retrieved PNG signature and SHA256 match artifact metadata");
        Check(System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(16, 4)) == metadata.GetProperty("width").GetUInt32() && System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(20, 4)) == metadata.GetProperty("height").GetUInt32(), "retrieved PNG IHDR matches reported pixel dimensions");
        await File.WriteAllBytesAsync(output, bytes);
    }
    // A minimal synthetic, redistributable PDF exercises the Windows backend without Office.
    internal static void PdfFixture(string path)
    {
        var objects = new List<string> { "<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R 5 0 R 7 0 R] /Count 3 >>" };
        string[] boxes = ["720 360", "360 720", "600 600"], colors = ["0.8 0.1 0.1", "0.1 0.6 0.2", "0.1 0.2 0.8"];
        for (int i = 0; i < 3; i++)
        {
            int content = 4 + i * 2;
            objects.Add($"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {boxes[i]}] /Resources << >> /Contents {content} 0 R >>");
            string stream = $"{colors[i]} rg 20 20 200 200 re f\n"; objects.Add($"<< /Length {Encoding.ASCII.GetByteCount(stream)} >>\nstream\n{stream}endstream");
        }
        using var file = new FileStream(path, FileMode.CreateNew); using var writer = new StreamWriter(file, Encoding.ASCII) { NewLine = "\n" };
        writer.Write("%PDF-1.4\n"); writer.Flush(); var offsets = new List<long> { 0 };
        for (int i = 0; i < objects.Count; i++) { offsets.Add(file.Position); writer.Write($"{i + 1} 0 obj\n{objects[i]}\nendobj\n"); writer.Flush(); }
        long xref = file.Position; writer.Write($"xref\n0 {objects.Count + 1}\n0000000000 65535 f \n");
        foreach (long offset in offsets.Skip(1)) writer.Write($"{offset:D10} 00000 n \n");
        writer.Write($"trailer\n<< /Size {objects.Count + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n");
    }
    public static async Task RunAsync(string directory, bool office, bool clippingOnly = false, bool leaseOnly = false)
    {
        Directory.CreateDirectory(directory);
        if (leaseOnly) { await TargetedLease(directory); return; }
        if (clippingOnly) { using var reviewTools = new Tools(new FilePolicy([directory])); await Clipping(reviewTools, directory); return; }
        string pdf = Path.Combine(directory, "direct-pages.pdf"); PdfFixture(pdf); string original = Revision(pdf);
        var policy = new FilePolicy([directory]);
        using var tools = new Tools(policy);
        var first = Data(await tools.RenderPages(pdf, [2, 1], 900, 600));
        Check(first.GetProperty("target").GetProperty("pdfPageCount").GetInt32() == 3 && first.GetProperty("artifacts")[0].GetProperty("page").GetInt32() == 2, "direct PDF explicit nonfirst page and requested order");
        var a = first.GetProperty("artifacts")[0]; var b = first.GetProperty("artifacts")[1];
        Check(a.GetProperty("width").GetInt32() == 300 && a.GetProperty("height").GetInt32() == 600 && b.GetProperty("width").GetInt32() == 900 && b.GetProperty("height").GetInt32() == 450, "landscape/portrait aspect ratio within both dimension bounds");
        await Save(tools, first, Path.Combine(directory, "direct-page2.png")); await Save(tools, first, Path.Combine(directory, "direct-page1.png"), 1);
        Check(Revision(Path.Combine(directory, "direct-page2.png")) != Revision(Path.Combine(directory, "direct-page1.png")), "page2 PNG differs from page1");
        var reused = Data(await tools.RenderPages(pdf, [2, 1], 900, 600)); Check(reused.GetProperty("cache").GetProperty("hit").GetBoolean() && Artifact(first) == Artifact(reused), "same revision and selection reuse artifact IDs");
        Error(await tools.RenderPages(pdf, [4]), "page_out_of_range"); Error(await tools.RenderPages(pdf, [1, 1]), "invalid_input"); Error(await tools.RenderPages(pdf, Enumerable.Range(1, 9).ToArray()), "invalid_input"); Error(await tools.RenderPages(pdf, [1], 2401), "invalid_input");
        Error(await tools.RenderPages(pdf, [1], expectedRevision: "sha256:stale"), "stale_revision");
        using (var write = new FileStream(pdf, FileMode.Append)) write.Write("\n% revision change\n"u8);
        Error(await tools.GetRenderArtifact(Artifact(first)), "stale_artifact");
        var changed = Data(await tools.RenderPages(pdf, [2, 1], 900, 600)); Check(!changed.GetProperty("cache").GetProperty("hit").GetBoolean() && Artifact(changed) != Artifact(first), "fresh source hash invalidates old preview even without expectedRevision");
        Data(await tools.ClearRenderCache()); Error(await tools.GetRenderArtifact(Artifact(changed)), "artifact_unavailable"); Check(policy.InternalDirectories.ToArray().Length == 0, "clear removes known cached artifacts and source locks are absent");
        string broken = Path.Combine(directory, "corrupt.pdf"); File.WriteAllText(broken, "%PDF-broken"); Error(await tools.RenderPages(broken, [1]), "invalid_pdf");
        string oversized = Path.Combine(directory, "oversized.pdf"); using (var stream = new FileStream(oversized, FileMode.CreateNew)) stream.SetLength(Pdf.MaxBytes + 1); Error(await tools.RenderPages(oversized, [1]), "pdf_limit"); File.Delete(oversized);
        Error(await tools.RenderPages(Path.Combine(Path.GetDirectoryName(directory)!, "outside.pdf"), [1]), "out_of_root");
        using (var expire = new RenderService(new FilePolicy([directory]), TimeSpan.FromMilliseconds(100)))
        {
            var rendered = JsonSerializer.SerializeToElement(await expire.RenderPages(pdf, [1], 100, 100, null, default)); string id = Artifact(rendered);
            await Task.Delay(160); bool refused = false; try { await expire.Retrieve(id, null, default); } catch (FoliraException e) when (e.Code == "artifact_unavailable") { refused = true; }
            Check(refused, "monotonic absolute cache expiry refuses artifact retrieval");
        }
        // Retrieval rechecks root/source access, including a missing saved source.
        string missing = Path.Combine(directory, "removed.pdf"); File.Copy(pdf, missing); var missingPreview = Data(await tools.RenderPages(missing, [1])); File.Delete(missing); Error(await tools.GetRenderArtifact(Artifact(missingPreview)), "file_not_found");
        Data(await tools.ClearRenderCache());
        string x = Path.Combine(directory, "bounded.xlsx"); Data(await tools.CreateWorkbook(x, new([new("Data", [new("A1", text: "top")])])));
        Error(await tools.RenderRange(x, "Data", "A99990:K100990"), "selection_limit"); Error(await tools.ExportPdf(x, Path.Combine(directory, "deep-refused.pdf"), "Data", "A1048570:A1048580"), "selection_limit"); Check(!Office.Busy && !File.Exists(Path.Combine(directory, "deep-refused.pdf")), "oversized/out-of-sheet range/export refused before Office activation or publication");
        // Quarantine from an earlier operation cannot transfer this unstarted job's leases.
        bool previousQuarantine = Office.NativeQuarantined; string? priorDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        try
        {
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "0"); Office.NativeQuarantined = true;
            if (Type.GetTypeFromProgID("Excel.Application") is not null)
            {
                int stageCount = policy.InternalDirectories.ToArray().Length;
                tools.Renders.SnapshotReady = snapshot =>
            {
                bool writeBlocked = false, renameBlocked = false;
                try { using var stream = File.Open(snapshot, FileMode.Open, FileAccess.ReadWrite, FileShare.None); } catch (IOException) { writeBlocked = true; }
                try { File.Move(snapshot, snapshot + ".moved"); } catch (IOException) { renameBlocked = true; }
                Check(writeBlocked && renameBlocked && Revision(snapshot) == Revision(x), "native snapshot read lease prevents content/rename substitution and binds original revision");
            };
                try { Error(await tools.RenderRange(x, "Data", "A1:B2"), "cleanup_unknown"); }
                finally { tools.Renders.SnapshotReady = null; }
                Check(policy.InternalDirectories.ToArray().Length == stageCount, "preexisting native quarantine does not leak an unstarted request's artifact lease");
                using var unlocked = File.Open(x, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            }
            else Console.WriteLine("SKIP: render-specific prior-quarantine probe requires registered Excel; no activation is performed.");
        }
        finally { Office.NativeQuarantined = previousQuarantine; Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", priorDisabled); }
        var oldest = Data(await tools.RenderPages(pdf, [1], 64, 64));
        for (int i = 1; i <= 16; i++) Data(await tools.RenderPages(pdf, [1], 64 + i, 64));
        Error(await tools.GetRenderArtifact(Artifact(oldest)), "artifact_unavailable");
        Check(JsonSerializer.SerializeToElement(tools.GetCapabilities()).GetProperty("data").GetProperty("diagnostics").GetProperty("renderCache").GetProperty("entries").GetInt32() == 16 && JsonSerializer.SerializeToElement(tools.GetCapabilities()).GetProperty("data").GetProperty("diagnostics").GetProperty("renderCache").GetProperty("bytes").GetInt64() <= RenderService.MaxCacheBytes, "render cache enforces entry and aggregate byte bounds");
        Data(await tools.ClearRenderCache());
        var tamper = Data(await tools.RenderPages(pdf, [1], 64, 64));
        string png = Directory.GetFiles(policy.InternalDirectories.ToArray().Single(), "page-0.png").Single(); File.WriteAllBytes(png, [1, 2, 3]);
        Error(await tools.GetRenderArtifact(Artifact(tamper)), "artifact_changed"); Data(await tools.ClearRenderCache());
        var pdfTamper = Data(await tools.RenderPages(pdf, [1], 100, 100));
        string privatePdf = Directory.GetFiles(policy.InternalDirectories.ToArray().Single(), "source.pdf").Single();
        using (var append = new FileStream(privatePdf, FileMode.Append)) append.Write("\n% changed cache\n"u8);
        var repairedPdf = Data(await tools.RenderPages(pdf, [2], 110, 110));
        Check(!repairedPdf.GetProperty("cache").GetProperty("pdfReused").GetBoolean(), "tampered cross-page PDF cache is evicted and regenerated");
        Data(await tools.ClearRenderCache());
        var exactTamper = Data(await tools.RenderPages(pdf, [1], 100, 100));
        string exactPng = Directory.GetFiles(policy.InternalDirectories.ToArray().Single(), "page-0.png").Single(); File.WriteAllBytes(exactPng, [1, 2, 3]);
        var repairedExact = Data(await tools.RenderPages(pdf, [1], 100, 100));
        Check(!repairedExact.GetProperty("cache").GetProperty("hit").GetBoolean() && Artifact(exactTamper) != Artifact(repairedExact), "corrupt exact cache is rebuilt and reported as a miss");
        Data(await tools.ClearRenderCache());
        using (var cancelled = new CancellationTokenSource()) { cancelled.Cancel(); Error(await tools.RenderPages(pdf, [1], cancellationToken: cancelled.Token), "cancelled"); }
        string pathFormula = Path.Combine(directory, "path-sensitive.xlsx");
        PackageWriter.Workbook(null, pathFormula, new([new("Data", [new("A1", formula: "CELL(\"filename\")")])]), false);
        Error(await tools.RenderRange(pathFormula, "Data", "A1:B2"), "unsupported_path_formula");
        Check(!Office.Busy, "path-sensitive render formulas refused before native activation");
        LinkedWorkbooks(directory);
        string w = Path.Combine(directory, "unsafe-fields.docx"); Data(await tools.CreateWord(w, new([new("paragraph", "Synthetic")])));
        Modify(w, "word/document.xml", xml => { xml.Descendants(ReadingPackage.W + "p").First().Add(new XElement(ReadingPackage.W + "fldSimple", new XAttribute(ReadingPackage.W + "instr", "INCLUDETEXT unsafe"))); return xml; });
        Error(await tools.RenderPages(w, [1]), "unsupported_native_content");
        string external = Path.Combine(directory, "external.docx"); File.Copy(w, external); Modify(external, "word/_rels/document.xml.rels", xml => { xml.Root!.Add(new XElement(ReadingPackage.P + "Relationship", new XAttribute("Id", "unsafe"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"), new XAttribute("Target", "https://example.invalid/image.png"), new XAttribute("TargetMode", "External"))); return xml; }); Error(await tools.RenderPages(external, [1]), "unsupported_native_content");
        await Protocol(directory, pdf);
        if (office) await Native(tools, directory); else Console.WriteLine("SKIP: native render/style/clipping/chart fixtures require --office; direct PDF and official SDK checks completed.");
        Check(Revision(pdf) != original, "only explicit synthetic revision fixture changed; rendering never writes sources");
        Console.WriteLine("M5 render verification complete; local synthetic/SDK evidence, product clients and clean-host M6 remain untested.");
    }
    // A workbook whose A1 reads another workbook through a relative link, as Microsoft 365 stores it.
    static string LinkedWorkbook(string directory, string name, string link = "")
    {
        const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        string path = Path.Combine(directory, name);
        if (link == "") link = $"<externalBook xmlns:r='{rel}' r:id='rId1'><x:alternateUrls xmlns:x='http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021' driveId='secret-drive' itemId='secret-item'><x:absoluteUrl r:id='rId2'/></x:alternateUrls><sheetNames><sheetName val='Rates'/></sheetNames><sheetDataSet><sheetData sheetId='0'><row r='1'><cell r='A1'><v>4711</v></cell></row></sheetData></sheetDataSet></externalBook>";
        ExcelDirectVerification.Package(path, [new("Data", $"<worksheet xmlns='{main}'><sheetData><row r='1'><c r='A1'><f>[1]Rates!$A$1</f><v>4711</v></c><c r='B1' t='inlineStr'><is><t>linked value</t></is></c></row></sheetData></worksheet>")],
            "<externalReferences><externalReference r:id='x1'/></externalReferences>", new()
            {
                ["xl/externalLinks/externalLink1.xml"] = ($"<externalLink xmlns='{main}'>{link}</externalLink>", "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"),
                ["xl/externalLinks/_rels/externalLink1.xml.rels"] = ($"<Relationships xmlns='{ReadingPackage.P}'><Relationship Id='rId1' Type='{rel}/externalLinkPath' Target='../shared/rates.xlsx' TargetMode='External'/><Relationship Id='rId2' Type='{rel}/externalLinkPath' Target='https://example.invalid/rates.xlsx' TargetMode='External'/></Relationships>", null),
            }, $"<Relationship Id='x1' Type='{rel}/externalLink' Target='externalLinks/externalLink1.xml'/>");
        return path;
    }
    static void LinkedWorkbooks(string directory)
    {
        static string? Refusal(Action action) { try { action(); return null; } catch (FoliraException e) { return e.Code; } }
        string linked = LinkedWorkbook(directory, "linked.xlsx"), plain = Path.Combine(directory, "bounded.xlsx");
        Check(RenderService.Preflight(linked, true, workbookLinks: true) && !RenderService.Preflight(plain, true, workbookLinks: true), "a render accepts relative links to other workbooks");
        Check(Refusal(() => RenderService.Preflight(linked, true)) == "unsupported_relative_link", "restructuring still refuses them");
        foreach (var (name, link) in new[] { ("dde", "<ddeLink ddeService='excel' ddeTopic='x'/>"), ("ole", "<oleLink xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' r:id='rId1' progId='Excel.Sheet'/>"), ("mixed", "<externalBook/><ddeLink ddeService='excel' ddeTopic='x'/>") })
            Check(Refusal(() => RenderService.Preflight(LinkedWorkbook(directory, "linked-" + name + ".xlsx", link), true, workbookLinks: true)) == "unsupported_native_content", "a render refuses a " + name + " link");
        string image = LinkedWorkbook(directory, "linked-image.xlsx");
        Modify(image, "xl/_rels/workbook.xml.rels", xml => { xml.Root!.Add(new XElement(ReadingPackage.P + "Relationship", new XAttribute("Id", "e"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"), new XAttribute("Target", "https://example.invalid/a"), new XAttribute("TargetMode", "External"))); return xml; });
        Check(Refusal(() => RenderService.Preflight(image, true, workbookLinks: true)) == "unsupported_native_content", "an external relationship outside the link parts is still refused");
        string detached = Path.Combine(directory, "linked-detached.xlsx"); File.Copy(linked, detached); WorkbookLinks.Detach(detached);
        using var zip = ZipFile.OpenRead(detached);
        string all = string.Concat(zip.Entries.Select(e => { using var reader = new StreamReader(e.Open()); return reader.ReadToEnd(); }));
        Check(!all.Contains("rates.xlsx") && !all.Contains("example.invalid") && !all.Contains("secret-") && all.Contains("<v>4711</v></cell>") && all.Contains("folira-detached-link-1.xlsx"), "the detached snapshot names no original target and keeps the stored values");
    }
    static void Modify(string path, string name, Func<XDocument, XDocument> change)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update); XDocument xml; using (var stream = zip.GetEntry(name)!.Open()) xml = XDocument.Load(ReadingPackage.Reader(stream)); zip.GetEntry(name)!.Delete(); using var output = zip.CreateEntry(name).Open(); change(xml).Save(output);
    }
    static async Task Protocol(string directory, string pdf)
    {
        var start = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira M5 test", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
        var list = await client.ListToolsAsync(); Check(new[] { "render_pages", "render_range", "get_render_artifact", "export_pdf" }.All(name => list.Any(t => t.Name == name)) && !list.Any(t => t.Name == "clear_render_cache"), "official SDK discovers all M5 tools; cache clearing is not a tool");
        Check(list.Single(t => t.Name == "render_pages").JsonSchema.ToString().Contains("pages") && list.Single(t => t.Name == "render_range").JsonSchema.ToString().Contains("sheet"), "official SDK page/range schemas expose explicit selection");
        var rendered = Data(await client.CallToolAsync("render_pages", new Dictionary<string, object?> { ["path"] = pdf, ["pages"] = new[] { 3, 1 }, ["maxWidth"] = 700, ["maxHeight"] = 500 }));
        var image = await client.CallToolAsync("get_render_artifact", new Dictionary<string, object?> { ["artifactId"] = Artifact(rendered) }); Data(image); Check(image.Content.OfType<ImageContentBlock>().Single().MimeType == "image/png", "official SDK retrieves one inline PNG for selected page");
        Check(Data(await client.CallToolAsync("capabilities")).GetProperty("diagnostics").GetProperty("renderCache").GetProperty("entries").GetInt32() == 1, "SDK capabilities diagnostics show the one cached render without Office activation");
    }
    static async Task Native(Tools tools, string directory)
    {
        Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "0"); string image = Path.Combine(directory, "original-image.png"); ColorFixture(image);
        foreach (string preset in new[] { "plain", "report", "compact" })
        {
            string x = Path.Combine(directory, preset + ".xlsx"), w = Path.Combine(directory, preset + ".docx");
            Data(await tools.CreateWorkbook(x, new([new("First", [new("A1", text: "WRONG FIRST SHEET")]), new("Review", [new("A1", text: "Item"), new("B1", text: "Amount"), new("A2", text: "TABLE-001"), new("B2", number: 12.5, style: new(numberFormat: "0.00", fill: "FFF2CC", fontColor: "17365D", border: "thin")), new("A3", text: "Long text wraps over several words within this intentionally bounded column.", style: new(wrap: true)), new("B3", number: 45)], [new(1, 34), new(2, 16)], tables: [new("ReviewItems", "A1:B3")])], preset)));
            string revision = Revision(x); var range = Data(await tools.RenderRange(x, "Review", "A1:D10")); await Save(tools, range, Path.Combine(directory, preset + "-excel.png")); Check(Revision(x) == revision && range.GetProperty("target").GetProperty("sheet").GetString() == "Review", preset + " nonfirst worksheet print-layout preview preserves source");
            var blocks = new List<WordBlock> { new("title", "Folira " + preset + " review"), new("heading", "Synthetic style family"), new("paragraph", "A bounded report with a table, long text, an original embedded image and page numbering. All values are synthetic."), new("table", rows: [["Key", "Status"], ["ITEM-001", "Ready for visual review"]]), new("image", imagePath: image, expectedImageRevision: Revision(image), widthInches: .75, heightInches: .5) };
            for (int i = 0; i < 24; i++) blocks.Add(new("paragraph", $"Paragraph {i + 1}: " + string.Join(' ', Enumerable.Repeat("Flowing text checks pagination and wrapping without manual clipping.", 4))));
            Data(await tools.CreateWord(w, new(blocks.ToArray(), preset, header: "Synthetic visual fixtures", footer: "Folira M5", pageNumbers: true)));
            revision = Revision(w); var pages = Data(await tools.RenderPages(w, [2, 1])); await Save(tools, pages, Path.Combine(directory, preset + "-word-page2.png")); await Save(tools, pages, Path.Combine(directory, preset + "-word-page1.png"), 1);
            Check(pages.GetProperty("target").GetProperty("pdfPageCount").GetInt32() >= 2 && Revision(w) == revision, preset + " Word multipage selection and unchanged source");
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
            try
            {
                var other = Data(await tools.RenderPages(w, [1], 800, 800));
                Check(other.GetProperty("cache").GetProperty("pdfReused").GetBoolean(), "changed Word page/dimensions reuse revision-verified PDF without Office activation");
            }
            finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "0"); }
            string output = Path.Combine(directory, preset + ".pdf"); var exported = Data(await tools.ExportPdf(w, output, expectedRevision: revision)); Check(exported.GetProperty("output").GetProperty("revision").GetString() == Revision(output) && await Pdf.PageCountAsync(output) >= 2, preset + " persisted all-page Word PDF with verified revision"); Error(await tools.ExportPdf(w, output), "output_exists");
            Data(await tools.ClearRenderCache()); Check(File.Exists(output), "cache clear retains persisted export");
        }
        string linked = LinkedWorkbook(directory, "linked-native.xlsx"), linkedRevision = Revision(linked);
        var linkedRange = Data(await tools.RenderRange(linked, "Data", "A1:B2")); await Save(tools, linkedRange, Path.Combine(directory, "linked-excel.png"));
        string linkedPdf = Path.Combine(directory, "linked.pdf"); var linkedExport = Data(await tools.ExportPdf(linked, linkedPdf, "Data", "A1:B2"));
        Check(new[] { linkedRange, linkedExport }.All(r => r.GetProperty("method").GetString() == "excel-print-area; " + WorkbookLinks.Method) && Revision(linked) == linkedRevision, "a workbook with a relative link renders and exports from a detached snapshot and says so");
        await ChartFixture(tools, directory);
        await Clipping(tools, directory);
        Data(await tools.ClearRenderCache()); Data(await tools.CloseNativeSession());
        Console.WriteLine("VISUAL REVIEW REQUIRED: linked-excel.png (4711), plain/report/compact Word page1/page2, Excel, native-chart-merge.png and clipping-before/after.png in " + directory);
    }
    static async Task TargetedLease(string directory)
    {
        var policy = new FilePolicy([directory]);
        using var tools = new Tools(policy);
        string word = Path.Combine(directory, "lease.docx"), book = Path.Combine(directory, "lease.xlsx");
        Data(await tools.CreateWord(word, new([new("title", "Immutable native snapshot"), new("paragraph", "Synthetic Word source under an exact revision read lease.")])));
        Data(await tools.CreateWorkbook(book, new([new("Unused", [new("A1", text: "Not selected")]), new("Review", [new("A1", text: "Immutable snapshot"), new("B2", number: 12.5)])])));
        string wordRevision = Revision(word), bookRevision = Revision(book); int checkedSnapshots = 0;
        tools.Renders.SnapshotReady = snapshot =>
        {
            bool writeBlocked = false, renameBlocked = false;
            try { using var stream = File.Open(snapshot, FileMode.Open, FileAccess.ReadWrite, FileShare.None); } catch (IOException) { writeBlocked = true; }
            try { File.Move(snapshot, snapshot + ".moved"); } catch (IOException) { renameBlocked = true; }
            Check(writeBlocked && renameBlocked && Revision(snapshot) == (Path.GetExtension(snapshot) == ".docx" ? wordRevision : bookRevision), "actual Office input snapshot is immutable and matches the original SHA256"); checkedSnapshots++;
        };
        var wordImage = Data(await tools.RenderPages(word, [1])); await Save(tools, wordImage, Path.Combine(directory, "lease-word.png"));
        Check(wordImage.GetProperty("native").GetProperty("printLinkUpdatesDisabled").GetBoolean() && wordImage.GetProperty("native").GetProperty("printFieldUpdatesDisabled").GetBoolean(), "native Word reports disabled print-time link/field updates");
        var excelImage = Data(await tools.RenderRange(book, "Review", "A1:C5")); await Save(tools, excelImage, Path.Combine(directory, "lease-excel.png"));
        Check(checkedSnapshots == 2 && Revision(word) == wordRevision && Revision(book) == bookRevision, "Word/Excel snapshot leases preserve sources and native rendering succeeds");
        Data(await tools.ClearRenderCache()); Check(policy.InternalDirectories.ToArray().Length == 0, "completed native snapshot leases and artifact directories release cleanly");
    }
    static async Task Clipping(Tools tools, string directory)
    {
        // The narrow single-line cell deliberately clips its text. The agent reviews
        // before/after PNGs; the M4 same-copy edit widens it and enables wrapping.
        string clipping = Path.Combine(directory, "clipping.xlsx");
        Data(await tools.CreateWorkbook(clipping, new([new("Review", [new("A1", text: "Status"), new("B1", text: "Value"), new("A2", text: "DELIBERATELY CLIPPED REVIEW STATUS", style: new(wrap: false)), new("B2", number: 10)], [new(1, 8), new(2, 12)])], "plain")));
        var before = Data(await tools.RenderRange(clipping, "Review", "A1:C5")); await Save(tools, before, Path.Combine(directory, "clipping-before.png")); string oldId = Artifact(before), previous = Revision(clipping);
        var edit = Data(await tools.EditWorkbook(clipping, clipping, previous, new([new("Review", [new("A2", style: new(wrap: true))], [new(1, 48)])]), true));
        Error(await tools.GetRenderArtifact(oldId), "stale_artifact"); var after = Data(await tools.RenderRange(clipping, "Review", "A1:C5")); await Save(tools, after, Path.Combine(directory, "clipping-after.png"));
        Check(Revision(Path.Combine(directory, "clipping-before.png")) != Revision(Path.Combine(directory, "clipping-after.png")) && Revision(edit.GetProperty("checkpoint").GetProperty("path").GetString()!) == previous, "same-copy clipping revision changes preview and retains exact prior checkpoint");
        Data(await tools.ClearRenderCache());
    }
    static async Task ChartFixture(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "chart-merge.xlsx");
        // Generate a native-compatible chart package directly; charts are rendered
        // from the original worksheet and are never transformed by M4 authoring.
        Data(await tools.CreateWorkbook(path, new([new("Unused", [new("A1", text: "Not selected")]), new("Chart Review", [new("A1", text: "Merged native chart review"), new("A3", text: "Quarter"), new("B3", text: "Units"), new("A4", text: "Q1"), new("B4", number: 10), new("A5", text: "Q2"), new("B5", number: 20), new("A6", text: "Q3"), new("B6", number: 15)], [new(1, 28), new(2, 16)])])));
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            XNamespace s = ReadingPackage.S, r = ReadingPackage.R, p = ReadingPackage.P, ct = "http://schemas.openxmlformats.org/package/2006/content-types";
            XDocument Read(string part) { using var stream = zip.GetEntry(part)!.Open(); return XDocument.Load(ReadingPackage.Reader(stream)); }
            void Put(string part, XDocument xml) { zip.GetEntry(part)?.Delete(); using var stream = zip.CreateEntry(part).Open(); xml.Save(stream); }
            var sheet = Read("xl/worksheets/sheet2.xml"); sheet.Root!.Add(new XElement(s + "mergeCells", new XAttribute("count", 1), new XElement(s + "mergeCell", new XAttribute("ref", "A1:D1"))), new XElement(s + "drawing", new XAttribute(r + "id", "chartDrawing"))); Put("xl/worksheets/sheet2.xml", sheet);
            Put("xl/worksheets/_rels/sheet2.xml.rels", new(new XElement(p + "Relationships", new XElement(p + "Relationship", new XAttribute("Id", "chartDrawing"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"), new XAttribute("Target", "../drawings/drawing1.xml")))));
            Put("xl/drawings/drawing1.xml", XDocument.Parse("<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=''><xdr:nvGraphicFramePr><xdr:cNvPr id='2' name='Synthetic chart'/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x='0' y='0'/><a:ext cx='0' cy='0'/></xdr:xfrm><a:graphic><a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/chart'><c:chart xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' r:id='chart'/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"));
            Put("xl/drawings/_rels/drawing1.xml.rels", new(new XElement(p + "Relationships", new XElement(p + "Relationship", new XAttribute("Id", "chart"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"), new XAttribute("Target", "../charts/chart1.xml")))));
            Put("xl/charts/chart1.xml", XDocument.Parse("<c:chartSpace xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart'><c:chart><c:autoTitleDeleted val='1'/><c:plotArea><c:layout/><c:barChart><c:barDir val='col'/><c:grouping val='clustered'/><c:ser><c:idx val='0'/><c:order val='0'/><c:cat><c:strRef><c:f>'Chart Review'!$A$4:$A$6</c:f><c:strCache><c:ptCount val='3'/><c:pt idx='0'><c:v>Q1</c:v></c:pt><c:pt idx='1'><c:v>Q2</c:v></c:pt><c:pt idx='2'><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>'Chart Review'!$B$4:$B$6</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val='3'/><c:pt idx='0'><c:v>10</c:v></c:pt><c:pt idx='1'><c:v>20</c:v></c:pt><c:pt idx='2'><c:v>15</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val='1'/><c:axId val='2'/></c:barChart><c:catAx><c:axId val='1'/><c:scaling><c:orientation val='minMax'/></c:scaling><c:axPos val='b'/><c:crossAx val='2'/><c:crosses val='autoZero'/></c:catAx><c:valAx><c:axId val='2'/><c:scaling><c:orientation val='minMax'/></c:scaling><c:axPos val='l'/><c:crossAx val='1'/><c:crosses val='autoZero'/></c:valAx></c:plotArea><c:plotVisOnly val='1'/></c:chart></c:chartSpace>"));
            var types = Read("[Content_Types].xml"); types.Root!.Add(new XElement(ct + "Override", new XAttribute("PartName", "/xl/drawings/drawing1.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.drawing+xml")), new XElement(ct + "Override", new XAttribute("PartName", "/xl/charts/chart1.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"))); Put("[Content_Types].xml", types);
        }
        string original = Revision(path); var rendered = Data(await tools.RenderRange(path, "Chart Review", "A1:J17")); await Save(tools, rendered, Path.Combine(directory, "native-chart-merge.png"));
        var pdf = Data(await tools.ExportPdf(path, Path.Combine(directory, "chart-merge.pdf"), "Chart Review", "A1:J17")); Check(Revision(path) == original && pdf.GetProperty("output").GetProperty("pageCount").GetInt32() == 1, "native selected worksheet chart/merged cells and one-page PDF preserve source");
    }
    static void ColorFixture(string path)
    {
        // Reuse the tested M4 synthetic image writer without adding image dependencies.
        WritingVerification.WriteColorFixture(path);
    }
}
