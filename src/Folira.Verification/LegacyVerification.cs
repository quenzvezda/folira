using System.Buffers.Binary;
using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;

namespace Folira;

// legacy-test: .xlsm/.docm read directly (macros reported, never read or run), signature and
// encryption checks of .xls/.xlsb/.doc before Office, and refusals of the write, native and
// render tools. --office also saves real .xls/.xlsb/.doc fixtures with a test-owned Office and
// reads them through the conversion cache: identity, paging across re-conversion, timings,
// files open elsewhere, password and write-reservation protection. Synthetic fixtures only.
public static class LegacyVerification
{
    static void Check(bool value, string label) { if (!value) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static JsonElement Envelope(CallToolResult value) { using var doc = JsonDocument.Parse(value.Content.OfType<TextContentBlock>().First().Text); return doc.RootElement.Clone(); }
    static JsonElement Data(CallToolResult value) { var e = Envelope(value); if (value.IsError == true) throw new InvalidOperationException(e.ToString()); return e.GetProperty("data"); }
    static JsonElement Items(CallToolResult value) => Data(value).GetProperty("result").GetProperty("items");
    static (string? Code, string Text) Problem(CallToolResult value)
    {
        if (value.IsError != true) return (null, "");
        var error = Envelope(value).GetProperty("error");
        return (error.GetProperty("code").GetString(), error.GetProperty("message").GetString() + " " + error.GetProperty("action").GetString());
    }
    static void Refused(CallToolResult value, string code, string label, params string[] named)
    {
        var (actual, text) = Problem(value);
        Check(actual == code && named.All(n => text.Contains(n, StringComparison.Ordinal)), $"{label}: {code} ({actual}: {text})");
    }
    static string Revision(string path) { using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite); return "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant(); }
    static string Text(CallToolResult value) => value.Content.OfType<TextContentBlock>().First().Text;
    static string RelationshipId(JsonElement e)
    {
        if (e.ValueKind == JsonValueKind.Object)
            foreach (var p in e.EnumerateObject())
            {
                if (p.Name == "relationshipId" && p.Value.ValueKind == JsonValueKind.String) return p.Value.GetString()!;
                if (RelationshipId(p.Value) is { Length: > 0 } found) return found;
            }
        if (e.ValueKind == JsonValueKind.Array)
            foreach (var item in e.EnumerateArray())
                if (RelationshipId(item) is { Length: > 0 } found) return found;
        return "";
    }
    static void Measure(string name, double ms) => Console.WriteLine(FormattableString.Invariant($"MEASURE: {name} {ms:0} ms"));

    // A minimal version 3 compound file: FAT in sector 0, directory in sector 1, then each
    // stream in regular sectors (at least 4096 bytes, so no mini stream).
    internal static byte[] Compound(params (string Name, byte[] Data)[] streams)
    {
        const uint Free = 0xffffffff, End = 0xfffffffe, FatSector = 0xfffffffd, None = 0xffffffff;
        if (streams.Length > 3) throw new ArgumentException("At most three streams");
        var fat = new List<uint> { FatSector, End };
        var body = new List<byte>();
        var starts = new List<(uint Start, int Size)>();
        foreach (var (_, data) in streams)
        {
            int size = Math.Max(4096, data.Length), padded = (size + 511) / 512 * 512;
            uint start = (uint)fat.Count;
            int count = padded / 512;
            for (int i = 0; i < count; i++) fat.Add(i == count - 1 ? End : start + (uint)i + 1);
            body.AddRange(data);
            body.AddRange(new byte[padded - data.Length]);
            starts.Add((start, size));
        }
        byte[] header = new byte[512];
        LegacyContainer.CompoundSignature.CopyTo(header, 0);
        void H16(int at, ushort v) => BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(at), v);
        void H32(int at, uint v) => BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(at), v);
        H16(0x18, 0x3e); H16(0x1a, 3); H16(0x1c, 0xfffe); H16(0x1e, 9); H16(0x20, 6);
        H32(0x2c, 1); H32(0x30, 1); H32(0x38, 4096); H32(0x3c, End); H32(0x40, 0); H32(0x44, End); H32(0x48, 0);
        for (int i = 0; i < 109; i++) H32(0x4c + 4 * i, i == 0 ? 0 : Free);
        byte[] fatSector = new byte[512];
        for (int i = 0; i < 128; i++) BinaryPrimitives.WriteUInt32LittleEndian(fatSector.AsSpan(4 * i), i < fat.Count ? fat[i] : Free);
        byte[] directory = new byte[512];
        void Entry(int index, string name, byte type, uint right, uint child, uint start, uint size)
        {
            int at = index * 128;
            byte[] encoded = Encoding.Unicode.GetBytes(name);
            encoded.CopyTo(directory, at);
            BinaryPrimitives.WriteUInt16LittleEndian(directory.AsSpan(at + 0x40), (ushort)(name.Length == 0 ? 0 : encoded.Length + 2));
            directory[at + 0x42] = type;
            directory[at + 0x43] = 1;
            BinaryPrimitives.WriteUInt32LittleEndian(directory.AsSpan(at + 0x44), None);
            BinaryPrimitives.WriteUInt32LittleEndian(directory.AsSpan(at + 0x48), right);
            BinaryPrimitives.WriteUInt32LittleEndian(directory.AsSpan(at + 0x4c), child);
            BinaryPrimitives.WriteUInt32LittleEndian(directory.AsSpan(at + 0x74), start);
            BinaryPrimitives.WriteUInt32LittleEndian(directory.AsSpan(at + 0x78), size);
        }
        Entry(0, "Root Entry", 5, None, streams.Length > 0 ? 1u : None, End, 0);
        for (int i = 0; i < streams.Length; i++)
            Entry(i + 1, streams[i].Name, 2, i + 1 < streams.Length ? (uint)(i + 2) : None, None, starts[i].Start, (uint)starts[i].Size);
        for (int i = streams.Length + 1; i < 4; i++) Entry(i, "", 0, None, None, 0, 0);
        return [.. header, .. fatSector, .. directory, .. body];
    }
    internal static byte[] Biff(bool filePass, byte sheetType = 0)
    {
        var records = new List<byte>();
        void Record(ushort type, byte[] data) { records.AddRange(BitConverter.GetBytes(type)); records.AddRange(BitConverter.GetBytes((ushort)data.Length)); records.AddRange(data); }
        Record(0x0809, new byte[16]);
        if (filePass) Record(0x002f, new byte[6]);
        Record(0x0085, [0, 0, 0, 0, 0, sheetType, 1, (byte)'S']);
        Record(0x000a, []);
        return [.. records];
    }
    static byte[] Fib(bool encrypted)
    {
        byte[] fib = new byte[4096];
        BinaryPrimitives.WriteUInt16LittleEndian(fib, 0xa5ec);
        BinaryPrimitives.WriteUInt16LittleEndian(fib.AsSpan(10), (ushort)(encrypted ? 0x0100 : 0));
        return fib;
    }
    static void AddPart(string path, string name, byte[] bytes, string? contentType = null)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        using (var stream = zip.CreateEntry(name).Open()) stream.Write(bytes);
        if (contentType is null) return;
        var entry = zip.GetEntry("[Content_Types].xml")!;
        XDocument types;
        using (var stream = entry.Open()) types = XDocument.Load(stream);
        entry.Delete();
        foreach (var o in types.Root!.Elements().Where(e => (string?)e.Attribute("PartName") is "/xl/workbook.xml" or "/word/document.xml"))
            o.SetAttributeValue("ContentType", contentType);
        using var output = zip.CreateEntry("[Content_Types].xml").Open();
        types.Save(output);
    }

    public static async Task RunAsync(string directory, bool office)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use a fresh legacy evidence directory");
        Directory.CreateDirectory(directory);
        string files = Path.Combine(directory, "files");
        Directory.CreateDirectory(files);
        var policy = new FilePolicy([files]);
        var evidence = new Dictionary<string, object?>();
        string book = Path.Combine(files, "source.xlsx"), word = Path.Combine(files, "source.docx"), image = Path.Combine(files, "pixel.png");
        WritingVerification.WriteColorFixture(image);
        var tools = new Tools(policy);
        try
        {
            // create_workbook recalculates formulas through native Excel and refuses them without it,
            // so the direct-only fixture stores the totals as numbers. The direct checks read A1:C3;
            // --office keeps the formulas for the .xls formula check.
            Data(await tools.CreateWorkbook(book, new([
                new("Data", [new("A1", text: "Key"), new("B1", text: "Amount"), new("C1", text: "Due"), new("D1", text: "Total"),
                    new("A2", text: "ITEM-001"), new("B2", number: 12.5), new("C2", number: 46000, style: new(numberFormat: "yyyy-mm-dd")), office ? new("D2", formula: "B2*2") : new("D2", number: 25),
                    new("A3", text: "ITEM-002"), new("B3", number: 7), new("C3", number: 46001, style: new(numberFormat: "yyyy-mm-dd")), office ? new("D3", formula: "B3*2") : new("D3", number: 14)]),
                new("Notes", [new("A1", text: "Synthetic legacy notes")])])));
            Data(await tools.CreateWord(word, new([new("title", "Legacy review"), new("heading", "Scope"), new("paragraph", "Synthetic paragraph about ITEM-001."),
                new("table", rows: [["Key", "Status"], ["ITEM-001", "Ready"]]), new("image", imagePath: image, expectedImageRevision: Revision(image), widthInches: .5, heightInches: .5),
                new("heading", "Closing"), new("paragraph", "Last synthetic paragraph.")])));

            await Direct(tools, files, book, word);
            if (office) await Office(tools, files, book, word, evidence);
        }
        finally
        {
            tools.Dispose();
        }
        Check(policy.InternalDirectories.Length == 0, "shutdown deletes every conversion snapshot and staging directory");
        await File.WriteAllTextAsync(Path.Combine(directory, "legacy.json"), JsonSerializer.Serialize(new { office, evidence }, new JsonSerializerOptions { WriteIndented = true }));
    }

    static async Task Direct(Tools tools, string files, string book, string word)
    {
        // .xlsm and .docm: same parts as .xlsx/.docx plus a VBA part that is never read.
        string xlsm = Path.Combine(files, "macros.xlsm"), plainXlsm = Path.Combine(files, "plain.xlsm"), docm = Path.Combine(files, "macros.docm");
        File.Copy(book, xlsm); File.Copy(book, plainXlsm); File.Copy(word, docm);
        AddPart(xlsm, "xl/vbaProject.bin", Compound(("PROJECT", Encoding.ASCII.GetBytes("ID=\"{00000000}\""))), "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
        AddPart(plainXlsm, "docProps/custom-none.txt", [1], "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
        AddPart(docm, "word/vbaProject.bin", Compound(("PROJECT", Encoding.ASCII.GetBytes("ID=\"{00000000}\""))), "application/vnd.ms-word.document.macroEnabled.main+xml");
        var inspected = Data(await tools.Inspect(xlsm));
        Check(inspected.GetProperty("source").GetProperty("macros").GetString() == Tools.MacrosNote && inspected.GetProperty("source").GetProperty("revision").GetString() == Revision(xlsm)
            && !inspected.GetProperty("source").TryGetProperty("convertedFrom", out _), "inspect reads .xlsm directly and reports its macros: " + inspected.GetProperty("source"));
        Check(!Data(await tools.Inspect(plainXlsm)).GetProperty("source").TryGetProperty("macros", out _), ".xlsm without a VBA part reports no macros");
        RangeSelection[] all = [new("Data", "A1:C3")];
        Check(Items(await tools.Read(xlsm, ranges: all)).ToString() == Items(await tools.Read(book, ranges: all)).ToString(), ".xlsm ranges read exactly like the .xlsx they came from");
        RangeSelection[] unnamed = [new(null, "A1:C3")];
        Check(Items(await tools.Read(xlsm, ranges: unnamed, sheet: "Data")).ToString() == Items(await tools.Read(book, ranges: all)).ToString(), ".xlsm ranges accept a top-level sheet");
        string csv = Path.Combine(files, "sheet.csv");
        File.WriteAllText(csv, "Key,Amount\nITEM-001,1\n");
        Check(Items(await tools.Read(csv, ranges: [new(null, "A1:B2")], sheet: "csv")).ToString() == Items(await tools.Read(csv, ranges: [new("csv", "A1:B2")])).ToString(), "CSV ranges accept the top-level sheet csv");
        Refused(await tools.Read(csv, ranges: [new(null, "A1")], sheet: "Sheet1"), "sheet_not_found", "another top-level sheet of a CSV file is refused naming csv", "csv");
        Refused(await tools.Read(csv, sheet: "csv"), "invalid_input", "a top-level sheet of a CSV file still needs ranges", "ranges is required");
        Check(!Data(await tools.Read(xlsm, ranges: all)).GetProperty("source").TryGetProperty("macros", out _), "macros are reported by inspect only");
        Check(Items(await tools.FindRows(xlsm, ["Data"], "Key", "ITEM-002", ["Amount"])).ToString().Contains("unique_key", StringComparison.Ordinal), "find_rows reads .xlsm");
        Check(Data(await tools.Search(xlsm, "ITEM")).GetProperty("result").GetProperty("items").GetArrayLength() > 0, "search reads .xlsm");
        Check(Items(await tools.Compare(xlsm, book, new("Data", "A1:C3"), new("Data", "A1:C3"))).GetArrayLength() == 0, "compare .xlsm with .xlsx finds no differences");
        var docmOutline = Data(await tools.Inspect(docm));
        Check(docmOutline.GetProperty("source").GetProperty("macros").GetString() == Tools.MacrosNote && Items(await tools.Inspect(docm)).GetArrayLength() >= 2, "inspect reads the .docm outline and reports macros");
        var docmBlocks = Items(await tools.Read(docm));
        Check(docmBlocks.ToString() == Items(await tools.Read(word)).ToString(), ".docm blocks read exactly like the .docx");
        string rid = RelationshipId(docmBlocks);
        var picture = await tools.ReadWordImage(docm, rid, Revision(docm));
        Check(picture.IsError != true && picture.Content.OfType<ImageContentBlock>().Any(), "read_word_image reads a .docm image");
        Check(Items(await tools.Compare(docm, word)).GetArrayLength() == 0 && Data(await tools.Search(docm, "ITEM-001")).GetProperty("result").GetProperty("items").GetArrayLength() > 0, "compare and search read .docm");
        Data(await tools.ExportWordMarkdown(docm, Path.Combine(files, "docm.md")));
        Check(File.ReadAllText(Path.Combine(files, "docm.md")).Contains("Legacy review", StringComparison.Ordinal), "export_word_markdown accepts .docm");

        // Write, native and render tools keep refusing macro-enabled and legacy files, pointing at the read tools.
        string xls = Path.Combine(files, "plain.xls");
        File.WriteAllBytes(xls, Compound(("Workbook", Biff(false))));
        Refused(await tools.EditWorkbook(xlsm, Path.Combine(files, "edit.xlsm"), Revision(xlsm), new([new("Data", [new("A1", text: "x")])])), "unsupported_format", "edit_workbook refuses .xlsm", "Reading .xlsm, .xls and .xlsb");
        Refused(await tools.CreateWorkingCopy(docm, Path.Combine(files, "copy.docm"), Revision(docm)), "unsupported_format", "create_working_copy refuses .docm", "Reading .docm and .doc");
        Refused(await tools.ReadNativeRange(xls, "Data", "A1:B2"), "unsupported_format", "read_native_range refuses .xls", "Reading .xlsm, .xls and .xlsb");
        Refused(await tools.RenderRange(xlsm, "Data", "A1:B2"), "unsupported_format", "render_range refuses .xlsm");
        Refused(await tools.ExportWordMarkdown(book, Path.Combine(files, "book.md")), "invalid_input", "export_word_markdown refuses a workbook", "export_word_markdown exports Word documents");

        // Signature and container checks run on a private copy before Office could start.
        string previous = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") ?? "";
        Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
        try
        {
            string html = Path.Combine(files, "export.xls");
            File.WriteAllText(html, "<html><body><table><tr><td><img src=\"http://example.invalid/x.png\">1</td></tr></table></body></html>");
            // Was refused as unsupported_format; HTML is now read as a document without Office
            // (html-test covers it in depth) and its remote image is reported, never fetched.
            var htmlRead = Data(await tools.Read(html));
            Check(htmlRead.GetProperty("source").GetProperty("contentFormat").GetString() == "html" && htmlRead.ToString().Contains("http://example.invalid/x.png", StringComparison.Ordinal)
                && htmlRead.ToString().Contains("never fetched", StringComparison.Ordinal), "HTML saved as .xls is read as a document without Office; its remote image is never fetched");
            string text = Path.Combine(files, "notes.doc");
            File.WriteAllText(text, "{\\rtf1 plain text}");
            Refused(await tools.Read(text), "unsupported_format", "RTF/text saved as .doc is refused before Word", "Word 97-2003");
            string renamed = Path.Combine(files, "renamed.xls");
            File.Copy(book, renamed);
            // Was refused ("Rename it to .xlsx"); an OpenXML package under a legacy name is now read directly.
            RangeSelection[] renamedRange = [new("Data", "A1:B3")];
            var renamedRead = Data(await tools.Read(renamed, ranges: renamedRange));
            Check(renamedRead.GetProperty("source").GetProperty("contentFormat").GetString() == "xlsx" && renamedRead.GetProperty("result").GetProperty("items").ToString() == Data(await tools.Read(book, ranges: renamedRange)).GetProperty("result").GetProperty("items").ToString(),
                ".xlsx renamed to .xls is read directly (contentFormat xlsx)");
            Check(Items(await tools.Read(renamed, ranges: [new(null, "A1:B3")], sheet: "Data")).ToString() == renamedRead.GetProperty("result").GetProperty("items").ToString(), ".xls ranges accept a top-level sheet");
            string fakeXlsb = Path.Combine(files, "renamed.xlsb");
            File.Copy(book, fakeXlsb);
            Check(Data(await tools.Inspect(fakeXlsb)).GetProperty("source").GetProperty("contentFormat").GetString() == "xlsx", ".xlsx renamed to .xlsb is read directly (contentFormat xlsx)");
            string damaged = Path.Combine(files, "damaged.xls");
            File.WriteAllBytes(damaged, [.. LegacyContainer.CompoundSignature, .. new byte[504]]);
            Refused(await tools.Inspect(damaged), "invalid_document", "a damaged compound file is refused before Excel");
            string other = Path.Combine(files, "other.xls");
            File.WriteAllBytes(other, Compound(("PowerPoint Document", new byte[100])));
            Refused(await tools.Inspect(other), "unsupported_format", "a compound file without a workbook stream is refused", "without an Excel workbook stream");
            string encryptedDoc = Path.Combine(files, "encrypted.doc");
            File.WriteAllBytes(encryptedDoc, Compound(("WordDocument", Fib(true)), ("1Table", new byte[16])));
            var clock = Stopwatch.StartNew();
            Refused(await tools.Read(encryptedDoc), "password_protected", "an encrypted .doc is refused from its FIB, without Word", "password-protected");
            Check(clock.ElapsedMilliseconds < 5000, "the password refusal is immediate");
            string encryptedPackage = Path.Combine(files, "agile.xls");
            File.WriteAllBytes(encryptedPackage, Compound(("EncryptionInfo", new byte[64]), ("EncryptedPackage", new byte[64])));
            Refused(await tools.Inspect(encryptedPackage), "password_protected", "an encrypted OpenXML container named .xls is refused");
            string encryptedXlsb = Path.Combine(files, "agile.xlsb");
            File.Copy(encryptedPackage, encryptedXlsb);
            Refused(await tools.Inspect(encryptedXlsb), "password_protected", "an encrypted .xlsb container is refused");
            // A valid-looking legacy file reaches the conversion step, which needs Office.
            Refused(await tools.Inspect(xls), "backend_unavailable", "Office disabled: a clear error with the manual conversion hint", "save it as an Excel Workbook (.xlsx)");
            string plainDoc = Path.Combine(files, "plain.doc");
            File.WriteAllBytes(plainDoc, Compound(("WordDocument", Fib(false)), ("1Table", new byte[16])));
            Refused(await tools.Read(plainDoc), "backend_unavailable", "Office disabled for .doc", "Word Document (.docx)");
            string filePass = Path.Combine(files, "filepass.xls");
            File.WriteAllBytes(filePass, Compound(("Workbook", Biff(true))));
            Refused(await tools.Inspect(filePass), "backend_unavailable", "FILEPASS alone is left to Excel (default-password workbooks open without a prompt)");
            // Arguments and revisions are checked before any conversion.
            Refused(await tools.Read(xls, startBlock: 2), "invalid_input", "an argument of the other file type is refused before conversion", "startBlock");
            Refused(await tools.Read(xls, ranges: [new("Other", "A1")], sheet: "Data"), "invalid_input", "a top-level sheet that contradicts a range is refused before conversion", "different worksheets");
            Refused(await tools.Inspect(xls, expectedRevision: "sha256:stale"), "stale_revision", "expectedRevision is checked against the original before conversion");
            Refused(await tools.FindRows(plainDoc, ["Data"], "Key", "x", ["A"]), "invalid_input", "find_rows refuses a .doc before conversion", "workbooks only");
            Check(Revision(xls) == "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(xls))).ToLowerInvariant(), "refusals leave the sources unchanged");
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previous.Length == 0 ? null : previous); }
    }

    static async Task Office(Tools tools, string files, string book, string word, Dictionary<string, object?> evidence)
    {
        Console.WriteLine("Activating test-owned Excel/Word to save synthetic .xls/.xlsb/.doc fixtures.");
        LegacyConversions.Timeout = TimeSpan.FromSeconds(60);
        // create_workbook recalculated the fixture through the native Excel cache. Its idle cleanup
        // holds the shared lane for a few seconds about 30 s later; with the verification host's
        // zero lane wait a conversion at that moment would be refused as native_busy.
        Data(await tools.CloseNativeSession());
        async Task<string> Fixture(string kind, string input, string name, string mode = "legacy-fixture")
        {
            string output = Path.Combine(files, name);
            using var result = JsonDocument.Parse(await Folira.Office.RunAsync(kind, input, output, "A1:A1", mode: mode));
            var root = result.RootElement;
            Check(root.GetProperty("success").GetBoolean() && root.GetProperty("ownershipProven").GetBoolean() && root.GetProperty("ownedProcessExited").GetBoolean() && File.Exists(output), $"owned {kind} saved {name} ({mode}) and exited: " + (root.GetProperty("success").GetBoolean() ? "" : root.ToString()));
            return output;
        }
        string xls = await Fixture("excel", book, "legacy.xls"), xlsb = await Fixture("excel", book, "legacy.xlsb"), doc = await Fixture("word", word, "legacy.doc");
        string xlsRevision = Revision(xls);
        // Columns A:C: the .xlsx written by create_workbook has no cached formula results in D.
        RangeSelection[] all = [new("Data", "A1:C3")];

        // First read converts; the second finds the cached snapshot.
        var clock = Stopwatch.StartNew();
        var first = Data(await tools.Inspect(xls));
        double firstMs = clock.Elapsed.TotalMilliseconds;
        clock.Restart();
        var cached = Data(await tools.Read(xls, ranges: all));
        double cachedMs = clock.Elapsed.TotalMilliseconds;
        Measure("xls first read (conversion)", firstMs); Measure("xls cached read", cachedMs);
        evidence["xls"] = new { firstMs, cachedMs, convertMs = tools.Conversions.LastConvertMs(xls) };
        Check(first.GetProperty("source").GetProperty("revision").GetString() == xlsRevision && first.GetProperty("source").GetProperty("convertedFrom").GetString() == ".xls", "revision is the original .xls SHA256; convertedFrom names .xls");
        Check(first.GetProperty("result").GetProperty("items").EnumerateArray().Select(i => i.GetProperty("sheet").GetString()).SequenceEqual(["Data", "Notes"]), "converted .xls lists both worksheets");
        Check(cachedMs < firstMs && cachedMs < 3000, "a cached read does not start Office again");
        Check(cached.GetProperty("result").GetProperty("items").ToString() == Items(await tools.Read(book, ranges: all)).ToString(), ".xls values, dates and formula results equal the .xlsx they were saved from: " + cached.GetProperty("result").GetProperty("items"));
        Check(Items(await tools.Read(xls, ranges: [new(null, "A1:C3")], sheet: "Data")).ToString() == cached.GetProperty("result").GetProperty("items").ToString(), "converted .xls ranges accept a top-level sheet");
        Check(Items(await tools.Compare(xls, book, new("Data", "A1:C3"), new("Data", "A1:C3"))).GetArrayLength() == 0, "compare .xls with .xlsx (value mode) finds no differences");
        var formula = Items(await tools.Read(xls, ranges: [new("Data", "D2:D3")]))[0].ToString();
        Check(formula.Contains("25", StringComparison.Ordinal) && formula.Contains("B2*2", StringComparison.Ordinal), "the .xls formula and its stored result survive the conversion: " + formula);
        Check(Items(await tools.FindRows(xls, ["Data"], "Key", "ITEM-002", ["Amount"])).ToString().Contains("unique_key", StringComparison.Ordinal) && Data(await tools.Search(xls, "item-00")).GetProperty("result").GetProperty("items").GetArrayLength() > 0, "find_rows and search read .xls");
        Refused(await tools.Read(xls, ranges: all, expectedRevision: "sha256:stale"), "stale_revision", "expectedRevision binds the original file, also when the snapshot is cached");

        // Paging continues across a re-conversion after cache expiry only when the earlier pages are identical.
        var page = Data(await tools.Read(xls, ranges: [new("Data", "A1:C1"), new("Data", "A2:C2"), new("Data", "A3:C3")], pageSize: 1));
        Check(page.GetProperty("result").GetProperty("pagination").GetProperty("hasMore").GetBoolean(), "a one-item page of the .xls has a continuation: " + page.GetProperty("result").GetProperty("pagination"));
        string next = page.GetProperty("result").GetProperty("pagination").GetProperty("next").GetString()!;
        tools.Conversions.ExpireAll();
        clock.Restart();
        var after = await tools.Read(xls, ranges: [new("Data", "A1:C1"), new("Data", "A2:C2"), new("Data", "A3:C3")], pageSize: 1, continuation: next);
        Measure("xls re-conversion after expiry", clock.Elapsed.TotalMilliseconds);
        var (afterCode, afterText) = Problem(after);
        evidence["xlsContinuationAfterReconversion"] = afterCode ?? "continued";
        Check(afterCode is null or "conversion_changed", "continuation after re-conversion either continues or fails clearly: " + (afterCode ?? "continued") + " " + afterText);
        // The second item of the same three selections read from the .xlsx in one page (selection 1, row 2).
        if (afterCode is null) Check(Items(after)[0].ToString() == Items(await tools.Read(book, ranges: [new("Data", "A1:C1"), new("Data", "A2:C2"), new("Data", "A3:C3")]))[1].ToString(), "the continued page is the next range of the same content: " + Items(after)[0]);
        Check(Data(await tools.Read(xls, ranges: all)).GetProperty("result").GetProperty("items").ToString() == cached.GetProperty("result").GetProperty("items").ToString(), "an unchanged .xls converts again to the same items");

        var xlsbInspect = Data(await tools.Inspect(xlsb));
        Check(xlsbInspect.GetProperty("source").GetProperty("convertedFrom").GetString() == ".xlsb" && Items(await tools.Read(xlsb, ranges: all)).ToString() == cached.GetProperty("result").GetProperty("items").ToString(), ".xlsb converts and reads the same values");

        // Word: outline, blocks, image, search, compare and Markdown from the .doc snapshot.
        clock.Restart();
        var outline = Data(await tools.Inspect(doc));
        double docFirstMs = clock.Elapsed.TotalMilliseconds;
        clock.Restart();
        var blocks = Data(await tools.Read(doc));
        double docCachedMs = clock.Elapsed.TotalMilliseconds;
        Measure("doc first read (conversion)", docFirstMs); Measure("doc cached read", docCachedMs);
        evidence["doc"] = new { firstMs = docFirstMs, cachedMs = docCachedMs, convertMs = tools.Conversions.LastConvertMs(doc) };
        Check(outline.GetProperty("source").GetProperty("convertedFrom").GetString() == ".doc" && outline.GetProperty("source").GetProperty("revision").GetString() == Revision(doc)
            && outline.GetProperty("result").GetProperty("items").ToString().Contains("Scope", StringComparison.Ordinal), "inspect reads the .doc outline with the original revision");
        string text = blocks.GetProperty("result").GetProperty("items").ToString();
        Check(text.Contains("Synthetic paragraph about ITEM-001.", StringComparison.Ordinal) && text.Contains("Ready", StringComparison.Ordinal) && docCachedMs < docFirstMs, "read returns the .doc paragraphs and table from the cache");
        string rid = RelationshipId(blocks.GetProperty("result").GetProperty("items"));
        var picture = await tools.ReadWordImage(doc, rid, Revision(doc));
        Check(picture.IsError != true && picture.Content.OfType<ImageContentBlock>().Any(), "read_word_image returns the .doc image by its converted relationship id");
        Check(Data(await tools.Search(doc, "ITEM-001")).GetProperty("result").GetProperty("items").GetArrayLength() > 0 && Data(await tools.Compare(doc, word)).GetProperty("leftSource").GetProperty("convertedFrom").GetString() == ".doc", "search and compare read .doc");
        Data(await tools.ExportWordMarkdown(doc, Path.Combine(files, "doc.md")));
        Check(File.ReadAllText(Path.Combine(files, "doc.md")).Contains("Legacy review", StringComparison.Ordinal), "export_word_markdown converts a .doc");
        tools.Conversions.ExpireAll();
        Check(Data(await tools.Read(doc)).GetProperty("result").GetProperty("items").ToString() == text, "an unchanged .doc converts again to the same blocks and locators");

        // A file held open for writing by another program: converted from a private copy.
        string held = Path.Combine(files, "held.xls");
        File.Copy(xls, held);
        string heldRevision = Revision(held);
        using (new FileStream(held, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite))
        {
            var inspect = Data(await tools.Inspect(held));
            Check(inspect.GetProperty("source").TryGetProperty("openElsewhere", out _) && inspect.GetProperty("source").GetProperty("revision").GetString() == heldRevision, "a file open elsewhere converts from a private copy of its saved version");
        }
        Check(Revision(held) == heldRevision, "conversion never changes the original");
        Check(JsonDocument.Parse(JsonSerializer.Serialize(tools.Conversions.State)).RootElement.GetProperty("entries").GetInt32() <= LegacyConversions.MaxEntries, "the conversion cache keeps at most four snapshots");

        // Concurrency: a conversion does not block other requests, and two reads share one conversion.
        string fresh = await Fixture("excel", book, "fresh.xls");
        var a = tools.Inspect(fresh);
        var b = tools.Read(fresh, ranges: all);
        clock.Restart();
        _ = tools.GetCapabilities();
        Check(clock.ElapsedMilliseconds < 2000, "capabilities answers while a conversion runs");
        var results = await Task.WhenAll(a, b);
        Check(results.All(r => r.IsError != true), "concurrent reads of one file share its conversion: " + string.Join(" | ", results.Select(Text)));

        // Protection: open passwords fail fast with a clear error; write reservation reads normally.
        foreach (var (kind, input, name) in new[] { ("excel", book, "protected.xls"), ("word", word, "protected.doc") })
        {
            string encrypted = await Fixture(kind, input, name, "encrypted-fixture");
            clock.Restart();
            var refused = await tools.Inspect(encrypted);
            Measure(name + " refusal", clock.Elapsed.TotalMilliseconds);
            evidence[name] = new { code = Problem(refused).Code, ms = clock.Elapsed.TotalMilliseconds };
            Refused(refused, "password_protected", "an open-password " + name + " fails with a clear error, without a prompt", "password-protected");
            Check(clock.Elapsed.TotalSeconds < 45, name + " refusal is well within the conversion timeout");
        }
        foreach (var (kind, input, name) in new[] { ("excel", book, "reserved.xls"), ("word", word, "reserved.doc") })
        {
            string reserved = await Fixture(kind, input, name, "write-reserved-fixture");
            clock.Restart();
            var read = await tools.Inspect(reserved);
            Measure(name + " read", clock.Elapsed.TotalMilliseconds);
            evidence[name] = new { code = Problem(read).Code ?? "read", ms = clock.Elapsed.TotalMilliseconds };
            Check(read.IsError != true, "a write-reservation " + name + " opens read-only without a prompt: " + Text(read));
        }

        // A damaged workbook stream: refused or read, never a prompt or a hang.
        string corrupt = Path.Combine(files, "corrupt.xls");
        byte[] bytes = File.ReadAllBytes(xls);
        for (int i = bytes.Length / 2; i < Math.Min(bytes.Length, bytes.Length / 2 + 2048); i++) bytes[i] = 0xff;
        File.WriteAllBytes(corrupt, bytes);
        clock.Restart();
        var damaged = await tools.Inspect(corrupt);
        Measure("corrupt.xls", clock.Elapsed.TotalMilliseconds);
        evidence["corrupt.xls"] = new { code = Problem(damaged).Code ?? "read", ms = clock.Elapsed.TotalMilliseconds };
        Check(Problem(damaged).Code is null or "conversion_refused" or "invalid_document" or "unsupported_format", "a damaged .xls is refused or read without a prompt: " + (Problem(damaged).Code ?? "read"));
        Check(clock.Elapsed.TotalSeconds < 45, "the damaged file does not run into the timeout");
        Check(!Folira.Office.NativeQuarantined, "no conversion left the native lane quarantined");
    }
}
