using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// Synthetic, opt-in adverse-document and sustained-load diagnostics. No user files.
public static class HardeningVerification
{
    static readonly byte[] compoundMagic = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static JsonElement Envelope(CallToolResult result) { using var json = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text); return json.RootElement.Clone(); }
    static JsonElement Data(CallToolResult result) { var e = Envelope(result); if (result.IsError == true) throw new InvalidOperationException(e.ToString()); return e.GetProperty("data"); }
    static void Error(CallToolResult result, string code, string label) => Check(result.IsError == true && Envelope(result).GetProperty("error").GetProperty("code").GetString() == code, label + ": " + code);
    static string Revision(string path) { using var stream = File.OpenRead(path); return "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant(); }
    static Task<CallToolResult> Call(McpClient client, string tool, params (string Key, object? Value)[] args) => client.CallToolAsync(tool, args.ToDictionary(p => p.Key, p => p.Value)).AsTask();
    static WorkbookInput Book() => new([new("Data", [new("A1", text: "Key"), new("B1", text: "Amount"), new("C1", text: "Status"), new("A2", text: "ITEM-001"), new("B2", number: 12.5), new("C2", text: "Ready")])]);
    static async Task<McpClient> Client(string directory, bool office)
    {
        var start = Office.StartInfo("serve", "--root", directory);
        return await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira bounded hardening", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = office ? "0" : "1" }, ShutdownTimeout = TimeSpan.FromSeconds(15) }));
    }
    static void Part(string path, string name, Action<XDocument> change)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update); XDocument xml;
        using (var stream = zip.GetEntry(name)!.Open()) xml = XDocument.Load(ReadingPackage.Reader(stream));
        zip.GetEntry(name)!.Delete(); change(xml); using var output = zip.CreateEntry(name).Open(); xml.Save(output);
    }
    static object Counters(OwnedIdentity identity) { using var p = identity.Open(); Check(p is not null, "exact owned process remains live"); p!.Refresh(); return new { workingSetBytes = p.WorkingSet64, privateBytes = p.PrivateMemorySize64 }; }
    static bool Compound(string path) { using var s = File.OpenRead(path); Span<byte> b = stackalloc byte[8]; return s.Read(b) == 8 && b.SequenceEqual(compoundMagic); }
    static async Task Refusals(McpClient client, string path, string directory)
    {
        bool excel = Path.GetExtension(path) == ".xlsx"; string revision = Revision(path);
        var clock = Stopwatch.StartNew();
        Error(await Call(client, excel ? "inspect_workbook" : "read_word", ("path", path)), "unsupported_container", "direct compound refusal");
        if (excel) Error(await Call(client, "read_ranges", ("path", path), ("ranges", new[] { new RangeSelection("Data", "A1:C2") })), "unsupported_container", "typed range compound refusal");
        Error(excel ? await Call(client, "search_values", ("path", path), ("query", "ITEM")) : await Call(client, "read_word_outline", ("path", path)), "unsupported_container", "secondary reader compound refusal");
        Error(await Call(client, "create_working_copy", ("path", path), ("outputPath", Path.Combine(directory, "refused-copy" + Path.GetExtension(path))), ("expectedRevision", revision)), "unsupported_container", "copy validation compound refusal");
        if (excel)
        {
            Error(await Call(client, "read_native_range", ("path", path), ("sheet", "Data"), ("range", "A1:C2")), "unsupported_container", "native range compound preflight");
            Error(await Call(client, "recalculate_workbook", ("path", path), ("outputPath", Path.Combine(directory, "refused-recalc.xlsx")), ("sheet", "Data"), ("range", "A1:C2")), "unsupported_container", "recalculation compound preflight");
            Error(await Call(client, "edit_workbook", ("path", path), ("outputPath", Path.Combine(directory, "refused-edit.xlsx")), ("expectedRevision", revision), ("changes", Book())), "unsupported_container", "workbook edit compound refusal");
            Error(await Call(client, "render_range", ("path", path), ("sheet", "Data"), ("range", "A1:C2")), "unsupported_container", "Excel render compound preflight");
        }
        else
        {
            Error(await Call(client, "edit_word", ("path", path), ("outputPath", Path.Combine(directory, "refused-edit.docx")), ("expectedRevision", revision), ("edits", new[] { new WordEdit("word/document.xml#body/block/1", new("paragraph", "Refused")) })), "unsupported_container", "Word edit compound refusal");
            Error(await Call(client, "render_pages", ("path", path), ("pages", new[] { 1 })), "unsupported_container", "Word render compound preflight");
        }
        Error(await Call(client, "export_pdf", ("path", path), ("outputPath", Path.Combine(directory, "refused.pdf")), ("sheet", excel ? "Data" : null), ("range", excel ? "A1:C2" : null)), "unsupported_container", "PDF compound preflight");
        var caps = Data(await Call(client, "capabilities"));
        Check(!caps.GetProperty("nativeExcel").GetProperty("running").GetBoolean() && caps.GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32() == 0, "compound refusals leave native worker/cache unstarted");
        Check(Revision(path) == revision && !Directory.GetFiles(directory, "refused*").Any(), "compound refusal preserves source and publishes no output");
        Console.WriteLine("Compound refusal matrix completed in " + clock.ElapsedMilliseconds + "ms; no encrypted file opened in Office.");
    }
    public static async Task RunAsync(string directory, bool office, bool load)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh hardening evidence directory.");
        Directory.CreateDirectory(directory);
        var evidence = new List<object>(); var loadSamples = new List<object>(); var originals = new Dictionary<string, string>();
        var elapsed = Stopwatch.StartNew(); OwnedIdentity? nativeIdentity = null, workerIdentity = null;
        await using (var client = await Client(directory, office))
        {
            string book = Path.Combine(directory, "source.xlsx"), word = Path.Combine(directory, "source.docx"), pdf = Path.Combine(directory, "pages.pdf");
            Data(await Call(client, "create_workbook", ("outputPath", book), ("workbook", Book())));
            Data(await Call(client, "create_word", ("outputPath", word), ("document", new WordInput([new("paragraph", "Synthetic protection test")]))));
            RenderVerification.PdfFixture(pdf); originals[book] = Revision(book); originals[word] = Revision(word);
            foreach (string extension in new[] { ".xlsx", ".docx" })
            {
                string cfb = Path.Combine(directory, "signature-only" + extension); await File.WriteAllBytesAsync(cfb, compoundMagic.Concat(new byte[504]).ToArray());
                await Refusals(client, cfb, directory); evidence.Add(new { fixture = Path.GetFileName(cfb), containerOnly = true, encryptedClaim = false, status = "pass" });
            }
            string sheet = Path.Combine(directory, "sheet-protected.xlsx"); File.Copy(book, sheet);
            Part(sheet, "xl/worksheets/sheet1.xml", x => x.Root!.Element(ReadingPackage.S + "sheetData")!.AddAfterSelf(new XElement(ReadingPackage.S + "sheetProtection", new XAttribute("sheet", "1"))));
            string workbookProtected = Path.Combine(directory, "workbook-protected.xlsx"); File.Copy(book, workbookProtected);
            Part(workbookProtected, "xl/workbook.xml", x => x.Root!.Element(ReadingPackage.S + "sheets")!.AddBeforeSelf(new XElement(ReadingPackage.S + "workbookProtection", new XAttribute("lockStructure", "1"))));
            string workbookProtectedRevision = Revision(workbookProtected); originals[workbookProtected] = workbookProtectedRevision;
            Data(await Call(client, "inspect_workbook", ("path", workbookProtected)));
            Data(await Call(client, "read_ranges", ("path", workbookProtected), ("ranges", new[] { new RangeSelection("Data", "A1:C2") })));
            Error(await Call(client, "edit_workbook", ("path", workbookProtected), ("outputPath", Path.Combine(directory, "structure-edit.xlsx")), ("expectedRevision", workbookProtectedRevision), ("changes", Book())), "unsupported_edit", "workbook structure protection edit refused");
            Error(await Call(client, "create_workbook", ("outputPath", Path.Combine(directory, "structure-template.xlsx")), ("templatePath", workbookProtected), ("expectedTemplateRevision", workbookProtectedRevision), ("workbook", Book())), "unsupported_edit", "workbook structure protection template refused");
            Check(Revision(workbookProtected) == workbookProtectedRevision && !File.Exists(Path.Combine(directory, "structure-edit.xlsx")) && !File.Exists(Path.Combine(directory, "structure-template.xlsx")), "workbook protected source unchanged and no transformed outputs");
            evidence.Add(new { fixture = Path.GetFileName(workbookProtected), directRead = "pass", editAndTemplateRefusal = "unsupported_edit" });
            string sheetRevision = Revision(sheet); originals[sheet] = sheetRevision;
            Data(await Call(client, "read_ranges", ("path", sheet), ("ranges", new[] { new RangeSelection("Data", "A1:C2") })));
            Error(await Call(client, "edit_workbook", ("path", sheet), ("outputPath", Path.Combine(directory, "protected-edit.xlsx")), ("expectedRevision", sheetRevision), ("changes", Book())), "unsupported_edit", "sheet editing protection refused separately from encryption");
            foreach (string marker in new[] { "documentProtection", "writeProtection" })
            {
                string restricted = Path.Combine(directory, marker + ".docx"); File.Copy(word, restricted);
                using (var z = ZipFile.Open(restricted, ZipArchiveMode.Update))
                {
                    using var stream = z.CreateEntry("word/settings.xml").Open(); new XDocument(new XElement(ReadingPackage.W + "settings", new XElement(ReadingPackage.W + marker, new XAttribute(ReadingPackage.W + "enforcement", "1")))).Save(stream);
                }
                Part(restricted, "[Content_Types].xml", x => x.Root!.Add(new XElement(x.Root.Name.Namespace + "Override", new XAttribute("PartName", "/word/settings.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"))));
                Part(restricted, "word/_rels/document.xml.rels", x => x.Root!.Add(new XElement(ReadingPackage.P + "Relationship", new XAttribute("Id", "settings"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings"), new XAttribute("Target", "settings.xml"))));
                string revision = Revision(restricted); originals[restricted] = revision;
                var block = Data(await Call(client, "read_word", ("path", restricted))).GetProperty("result").GetProperty("items")[0].GetProperty("locator").GetString()!;
                Error(await Call(client, "edit_word", ("path", restricted), ("outputPath", Path.Combine(directory, marker + "-edit.docx")), ("expectedRevision", revision), ("edits", new[] { new WordEdit(block, new("paragraph", "Refused")) })), "unsupported_edit", "Word " + marker + " edit refused");
                Error(await Call(client, "create_word", ("outputPath", Path.Combine(directory, marker + "-template.docx")), ("templatePath", restricted), ("expectedTemplateRevision", revision), ("document", new WordInput([new("paragraph", "Refused")]))), "unsupported_edit", "Word " + marker + " template refused");
                Check(Revision(restricted) == revision && !File.Exists(Path.Combine(directory, marker + "-edit.docx")) && !File.Exists(Path.Combine(directory, marker + "-template.docx")), "Word protected sources unchanged and no transformed outputs");
                evidence.Add(new { fixture = Path.GetFileName(restricted), directRead = "pass", editAndTemplateRefusal = "unsupported_edit" });
            }
            Check(Revision(sheet) == sheetRevision && !File.Exists(Path.Combine(directory, "protected-edit.xlsx")), "sheet protection source unchanged and no transformed output");
            if (office)
            {
                Console.WriteLine("Activating test-owned Excel/Word to save synthetic password-encrypted files; results are never reopened in Office.");
                foreach (string kind in new[] { "excel", "word" })
                {
                    string input = kind == "excel" ? book : word, encrypted = Path.Combine(directory, "open-password" + Path.GetExtension(input));
                    using var result = JsonDocument.Parse(await Office.RunAsync(kind, input, encrypted, "A1:C2", encryptedFixture: true));
                    var fixture = result.RootElement.Clone(); await File.WriteAllTextAsync(Path.Combine(directory, kind + "-fixture.json"), fixture.ToString());
                    Check(fixture.GetProperty("success").GetBoolean() && fixture.GetProperty("ownershipProven").GetBoolean() && fixture.GetProperty("ownedProcessExited").GetBoolean() && Compound(encrypted), "real " + kind + " SaveAs open-password fixture and exact owner exit");
                    await Refusals(client, encrypted, directory); originals[encrypted] = Revision(encrypted);
                    evidence.Add(new { fixture = Path.GetFileName(encrypted), creation = "Office SaveAs open-password", compound = true, refusal = "unsupported_container", officeFixture = fixture });
                }
                // Protection restricts edits, not reads/rendering of a saved source.
                Data(await Call(client, "read_native_range", ("path", sheet), ("sheet", "Data"), ("range", "A1:C2")));
                Data(await Call(client, "close_native_session"));
                Data(await Call(client, "render_pages", ("path", Path.Combine(directory, "documentProtection.docx")), ("pages", new[] { 1 })));
                Check(Revision(sheet) == sheetRevision, "native read-only operations preserve editing protection source");
            }
            if (load)
            {
                // Three sources force periodic eviction of the two-source native cache.
                string[] books = [book, Path.Combine(directory, "second.xlsx"), Path.Combine(directory, "third.xlsx")]; File.Copy(book, books[1]); File.Copy(book, books[2]);
                var loadClock = Stopwatch.StartNew();
                for (int batch = 0; batch < 12; batch++)
                {
                    for (int i = 0; i < 25; i++)
                    {
                        int n = batch * 25 + i; string path = books[(n / 10) % 3];
                        Data(await Call(client, "read_ranges", ("path", path), ("ranges", new[] { new RangeSelection("Data", "A1:C2") })));
                        Data(await Call(client, "render_pages", ("path", pdf), ("pages", new[] { n % 3 + 1 }), ("maxWidth", 160 + n % 40 * 2), ("maxHeight", 160)));
                        if (office)
                        {
                            var native = Data(await Call(client, "read_native_range", ("path", path), ("sheet", "Data"), ("range", "A1:C2")));
                            var identity = native.GetProperty("native").GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!;
                            nativeIdentity ??= identity;
                            if (nativeIdentity != identity || native.GetProperty("native").GetProperty("items").GetArrayLength() != 6 || native.GetProperty("native").GetProperty("items").EnumerateArray().Single(c => c.GetProperty("address").GetString() == "B2").GetProperty("nativeValue").GetDouble() != 12.5)
                                throw new InvalidOperationException("Native owner/value changed during sustained load");
                        }
                        await Task.Delay(600); // Bounded multi-minute evidence; no forced collection.
                    }
                    var caps = Data(await Call(client, "capabilities")); var cache = caps.GetProperty("renderCache"); var nativeState = caps.GetProperty("nativeExcel");
                    Check(cache.GetProperty("entries").GetInt32() <= 16 && cache.GetProperty("bytes").GetInt64() <= RenderService.MaxCacheBytes && nativeState.GetProperty("cachedWorkbooks").GetInt32() <= 2, "sustained cache bounds batch " + (batch + 1));
                    if (office)
                    {
                        var wm = nativeState.GetProperty("workerMemory"); using var wp = Process.GetProcessById(wm.GetProperty("pid").GetInt32());
                        var current = OwnedIdentity.From(wp); Check(current.StartedUtcTicks == wm.GetProperty("startedUtcTicks").GetInt64(), "worker memory sample exact process time"); workerIdentity ??= current; Check(workerIdentity == current, "same exact worker throughout bounded load");
                    }
                    loadSamples.Add(new { batch = batch + 1, elapsedMs = loadClock.Elapsed.TotalMilliseconds, completedDirectReads = (batch + 1) * 25, completedPdfCalls = (batch + 1) * 25, completedNativeReads = office ? (batch + 1) * 25 : 0, parent = caps.GetProperty("processMemory"), worker = nativeState.GetProperty("workerMemory"), office = nativeIdentity is null ? null : Counters(nativeIdentity), renderCache = cache, native = nativeState });
                    await File.WriteAllTextAsync(Path.Combine(directory, "load-progress.json"), JsonSerializer.Serialize(loadSamples, Program.Json));
                    Console.WriteLine("Completed sustained batch " + (batch + 1) + "/12 at " + loadClock.Elapsed.TotalSeconds.ToString("F1") + "s.");
                }
                if (office)
                {
                    var idle = Stopwatch.StartNew(); JsonElement caps;
                    do { await Task.Delay(250); caps = Data(await Call(client, "capabilities")); }
                    while (idle.Elapsed < TimeSpan.FromSeconds(50) && (!nativeIdentity!.Exited() || !workerIdentity!.Exited() || caps.GetProperty("nativeExcel").GetProperty("running").GetBoolean() || caps.GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32() != 0));
                    Check(nativeIdentity!.Exited() && workerIdentity!.Exited() && !caps.GetProperty("nativeExcel").GetProperty("running").GetBoolean() && caps.GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32() == 0 && !caps.GetProperty("nativeExcel").GetProperty("quarantined").GetBoolean(), "settled default idle exits exact Office/worker and clears native cache");
                    evidence.Add(new { idleElapsedMs = idle.Elapsed.TotalMilliseconds, exactOfficeExited = nativeIdentity!.Exited(), exactWorkerExited = workerIdentity!.Exited(), native = caps.GetProperty("nativeExcel") });
                }
            }
            Data(await Call(client, "clear_render_cache")); Check(Data(await Call(client, "capabilities")).GetProperty("renderCache").GetProperty("entries").GetInt32() == 0, "completed render cache clears");
            Check(originals.All(p => Revision(p.Key) == p.Value), "all tracked synthetic originals unchanged");
        }
        Check(!Directory.GetDirectories(directory, ".folira-*").Any(), "stdio exit removes completed staging/cache directories");
        await File.WriteAllTextAsync(Path.Combine(directory, "hardening.json"), JsonSerializer.Serialize(new { schemaVersion = 1, version = Diagnostics.Version, status = "pass-for-bounded-synthetic-scope", officeRequested = office, loadRequested = load, elapsedMs = elapsed.Elapsed.TotalMilliseconds, directReads = load ? 300 : 0, pdfRenderCalls = load ? 300 : 0, nativeReads = load && office ? 300 : 0, memoryMethod = "OS working/private counters after each completed batch; parent, exact child worker creation time and exact owned Office process. No forced GC or cold OS cache; not a universal no-leak proof.", encryptionScope = office ? "real Excel and Word SaveAs open-password; containers refused before native activation; no encrypted Office Open" : "CFB signature-only simulation; actual encrypted Office fixtures pending", evidence, loadSamples }, Program.Json));
        Console.WriteLine("Bounded synthetic hardening diagnostics completed.");
    }
}
