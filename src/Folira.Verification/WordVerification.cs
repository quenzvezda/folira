using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// Synthetic-fixture verification for the Word feature track: block insertion/deletion,
// inline runs and hyperlinks, text search/outline, inherited heading styles and
// read-only related parts. Direct processing only; Office is never started.
public static partial class WordVerification
{
    static readonly XNamespace W = ReadingPackage.W, R = ReadingPackage.R, P = ReadingPackage.P;
    const string ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    const string RelationshipBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    static void Check(bool condition, string label)
    {
        if (!condition)
            throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static JsonElement Data(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true)
            throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }

    static void Error(CallToolResult result, string code, string label)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        string? actual = result.IsError == true ? doc.RootElement.GetProperty("error").GetProperty("code").GetString() : "success";
        Check(actual == code, $"{label} refused with {code}" + (actual == code ? "" : $" (actual {actual}: {doc.RootElement})"));
    }

    static JsonElement Items(CallToolResult result) => Data(result).GetProperty("result").GetProperty("items");

    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

    static XDocument Part(string path, string name)
    {
        using var zip = ReadingPackage.Open(path);
        return ReadingPackage.Load(zip, name);
    }

    static void Modify(string path, string name, Action<XDocument> change)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        XDocument xml;
        using (var input = zip.GetEntry(name)!.Open())
        using (var reader = ReadingPackage.Reader(input))
            xml = XDocument.Load(reader);
        change(xml);
        zip.GetEntry(name)!.Delete();
        using var output = zip.CreateEntry(name).Open();
        xml.Save(output);
    }

    static void AddPart(string path, string name, XElement root, string contentType, string relationshipType, string id)
    {
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        using (var output = zip.CreateEntry(name).Open())
            new XDocument(root).Save(output);
        Modify(path, "[Content_Types].xml", x => x.Root!.Add(new XElement(XName.Get("Override", ContentTypes),
            new XAttribute("PartName", "/" + name), new XAttribute("ContentType", contentType))));
        AddRelationship(path, relationshipType, name["word/".Length..], id);
    }

    static void AddRelationship(string path, string type, string target, string id, bool external = false)
        => Modify(path, "word/_rels/document.xml.rels", x => x.Root!.Add(new XElement(P + "Relationship",
            new XAttribute("Id", id), new XAttribute("Type", type.Contains("://") ? type : RelationshipBase + type),
            new XAttribute("Target", target), external ? new XAttribute("TargetMode", "External") : null)));

    static string L(int block) => "word/document.xml#body/block/" + block;

    static string[] Texts(Tools tools, string path)
        => Items(tools.ReadWord(path)).EnumerateArray()
            .Select(i => i.TryGetProperty("text", out var t) ? t.GetString()! : "<" + i.GetProperty("type").GetString() + ">").ToArray();

    static string Fresh(string directory, string name) => Path.Combine(directory, name + "-" + Guid.NewGuid().ToString("N")[..8] + ".docx");

    public static async Task RunAsync(string directory, bool office = false)
    {
        if (Directory.Exists(directory) && Directory.EnumerateFileSystemEntries(directory).Any())
            throw new ArgumentException("Choose a fresh verification directory");
        Directory.CreateDirectory(directory);
        string? priorDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
        try
        {
            using var tools = new Tools(new FilePolicy([directory]));
            await BlockEdits(tools, directory);
            await InlineRuns(tools, directory);
            await SearchAndOutline(tools, directory);
            await InheritedHeadings(tools, directory);
            await RelatedParts(tools, directory);
            await WordEditingVerification.RunAsync(tools, directory);
            await Protocol(directory);
        }
        finally
        {
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", priorDisabled);
        }
        if (office)
        {
            await WordEditingVerification.OfficeAsync(Path.Combine(directory, "office"));
            Console.WriteLine("Word feature verification complete, including owned Word-saved fixtures and native Word preview.");
            return;
        }
        Console.WriteLine("Word feature verification complete; synthetic direct-only fixtures, no Office activation.");
    }

    // Goal 1: replace/delete/insertBefore/insertAfter against original-revision locators.
    static async Task BlockEdits(Tools tools, string directory)
    {
        string source = Path.Combine(directory, "edits-source.docx");
        Data(await tools.CreateWord(source, new([new("title", "T"), new("heading", "H"), new("paragraph", "P1"), new("paragraph", "P2"), new("paragraph", "P3")])));
        string revision = Revision(source);

        string combined = Path.Combine(directory, "edits-combined.docx");
        Data(await tools.EditWord(source, combined, revision,
        [
            new(L(5), action: "insertAfter", blocks: [new("paragraph", "A1")]),
            new(L(1), action: "insertBefore", blocks: [new("paragraph", "Before title")]),
            new(L(3), new("paragraph", "P1 revised")),
            new(L(4), action: "delete"),
            new(L(3), action: "insertAfter", blocks: [new("paragraph", "After P1")]),
            new(L(5), action: "insertAfter", blocks: [new("paragraph", "A2"), new("heading", "A3", level: 2)]),
            new(L(3), action: "insertBefore", blocks: [new("bullet", "Before P1")]),
        ]));
        string[] expected = ["Before title", "T", "H", "Before P1", "P1 revised", "After P1", "P3", "A1", "A2", "A3"];
        Check(Texts(tools, combined).SequenceEqual(expected), "mixed insert/replace/delete edits resolve against original locators in request order");
        var last = Items(tools.ReadWord(combined))[9];
        Check(last.GetProperty("type").GetString() == "heading" && last.GetProperty("headingLevel").GetInt32() == 2, "inserted heading block authored with its style");
        Check(Revision(source) == revision, "distinct-output block edits leave the source unchanged");

        string legacy = Path.Combine(directory, "edits-legacy.docx");
        Data(await tools.EditWord(source, legacy, revision, [new WordEdit(L(2), new("paragraph", "Replaced H"))]));
        Check(Texts(tools, legacy)[1] == "Replaced H" && Texts(tools, legacy).Length == 5, "edit without action keeps replace semantics");

        WordEdit[][] conflicts =
        [
            [new(L(2), new("paragraph", "x")), new(L(2), action: "delete")],
            [new(L(2), new("paragraph", "x")), new(L(2), new("paragraph", "y"))],
            [new(L(2), action: "delete"), new(L(2), action: "delete")],
        ];
        foreach (var conflict in conflicts)
        {
            string output = Fresh(directory, "conflict");
            Error(await tools.EditWord(source, output, revision, conflict), "conflicting_edits", "two replace/delete edits on one block");
            Check(!File.Exists(output), "conflicting edits publish no output");
        }

        var invalid = new (string Label, WordEdit[] Edits)[]
        {
            ("delete with replacement", [new(L(1), new("paragraph", "x"), "delete")]),
            ("replace without replacement", [new(L(1))]),
            ("insertAfter without blocks", [new(L(1), action: "insertAfter")]),
            ("insertAfter with empty blocks", [new(L(1), action: "insertAfter", blocks: [])]),
            ("insertBefore with replacement", [new(L(1), new("paragraph", "x"), "insertBefore", [new("paragraph", "y")])]),
            ("replace with blocks", [new(L(1), new("paragraph", "x"), "replace", [new("paragraph", "y")])]),
            ("unknown action", [new(L(1), action: "move")]),
            ("table-cell locator", [new(L(1) + "/row/1/cell/1/block/1", new("paragraph", "x"))]),
            ("locator beyond this revision", [new(L(6), new("paragraph", "x"))]),
            ("deleting every block", Enumerable.Range(1, 5).Select(i => new WordEdit(L(i), action: "delete")).ToArray()),
            ("more than 1000 inserted blocks", [new(L(1), action: "insertAfter", blocks: Enumerable.Range(0, 1001).Select(i => new WordBlock("paragraph", "x")).ToArray())]),
        };
        foreach (var (label, edits) in invalid)
        {
            string output = Fresh(directory, "invalid");
            Error(await tools.EditWord(source, output, revision, edits), "invalid_input", label);
            Check(!File.Exists(output), label + " publishes no output");
        }
        string oversized = Fresh(directory, "oversized");
        Error(await tools.EditWord(source, oversized, revision, [new(L(1), action: "insertAfter", blocks: [new("paragraph", new string('x', 64001))])]), "item_limit", "inserted paragraph above 64000 characters");
        Check(!File.Exists(oversized), "oversized insertion publishes no output");

        string full = Path.Combine(directory, "edits-full.docx");
        Data(await tools.CreateWord(full, new(Enumerable.Range(1, 1000).Select(i => new WordBlock("paragraph", "Row " + i)).ToArray())));
        string overflow = Fresh(directory, "overflow");
        Error(await tools.EditWord(full, overflow, Revision(full), [new(L(1000), action: "insertAfter", blocks: [new("paragraph", "One too many")])]), "invalid_input", "insertion beyond 1000 body blocks");
        Check(!File.Exists(overflow), "body block bound publishes no output");

        string work = Path.Combine(directory, "edits-work.docx");
        Data(await tools.CreateWorkingCopy(source, work, revision));
        var revised = Data(await tools.EditWord(work, work, revision, [new(L(2), action: "delete"), new(L(5), action: "insertAfter", blocks: [new("paragraph", "Tail")])], true));
        Check(Revision(revised.GetProperty("checkpoint").GetProperty("path").GetString()!) == revision && Texts(tools, work).SequenceEqual(["T", "P1", "P2", "P3", "Tail"]), "same-copy delete/insert retains exact checkpoint");
        Error(await tools.EditWord(work, work, revision, [new(L(2), action: "delete")], true), "stale_revision", "locators from the previous revision");
    }

    // Goal 2: inline runs and external hyperlinks, written and read back.
    static async Task InlineRuns(Tools tools, string directory)
    {
        const string link = "https://example.invalid/folira/docs?a=1&b=2";
        const string mail = "mailto:review@example.invalid";
        WordRun[] runs =
        [
            new("Plain "), new("bold", bold: true), new(" and "), new("link", underline: true, hyperlink: link),
            new(" mail", hyperlink: mail), new(" italic\tunderlined\nline", italic: true, underline: true),
        ];
        string created = Path.Combine(directory, "runs.docx");
        Data(await tools.CreateWord(created, new([new("heading", runs: [new("Styled "), new("heading", italic: true)]), new("paragraph", runs: runs), new("paragraph", "Plain text block")])));
        var rels = Part(created, "word/_rels/document.xml.rels").Root!.Elements().Where(r => ((string?)r.Attribute("Type"))!.EndsWith("/hyperlink")).ToArray();
        Check(rels.Length == 2 && rels.All(r => (string?)r.Attribute("TargetMode") == "External") && rels.Any(r => (string?)r.Attribute("Target") == link) && rels.Any(r => (string?)r.Attribute("Target") == mail), "hyperlinks written as external relationships");
        Check(Part(created, "word/document.xml").Descendants(W + "hyperlink").Count() == 2, "hyperlink elements reference their relationships");

        var plain = Items(tools.ReadWord(created));
        Check(plain.EnumerateArray().All(i => !i.TryGetProperty("runs", out _)) && plain[1].GetProperty("text").GetString() == "Plain bold and link mail italic\tunderlined\nline", "default read_word output stays plain text without runs");
        var detailed = Items(tools.ReadWord(created, includeRuns: true));
        var expected = new List<Dictionary<string, object>>
        {
            new() { ["text"] = "Plain " },
            new() { ["text"] = "bold", ["bold"] = true },
            new() { ["text"] = " and " },
            new() { ["text"] = "link", ["underline"] = true, ["hyperlink"] = link },
            new() { ["text"] = " mail", ["underline"] = true, ["hyperlink"] = mail },
            new() { ["text"] = " italic\tunderlined\nline", ["italic"] = true, ["underline"] = true },
        };
        string originalRuns = detailed[1].GetProperty("runs").GetRawText();
        Check(originalRuns == JsonSerializer.Serialize(expected, Contract.OutputJson), "includeRuns returns merged bold/italic/underline/hyperlink runs");
        Check(detailed[0].GetProperty("type").GetString() == "heading" && detailed[0].GetProperty("runs")[1].GetProperty("italic").GetBoolean(), "heading runs keep inline formatting");
        Check(detailed[2].GetProperty("runs").GetArrayLength() == 1, "plain paragraph has one unformatted run");

        var parsed = JsonSerializer.Deserialize<WordRun[]>(originalRuns)!;
        string roundTrip = Path.Combine(directory, "runs-roundtrip.docx");
        Data(await tools.EditWord(created, roundTrip, Revision(created), [new(L(2), new("paragraph", runs: parsed))]));
        Check(Items(tools.ReadWord(roundTrip, includeRuns: true))[1].GetProperty("runs").GetRawText() == originalRuns, "read/edit round trip preserves inline formatting and hyperlinks");
        Check(Part(roundTrip, "word/_rels/document.xml.rels").Root!.Elements().Count(r => ((string?)r.Attribute("Type"))!.EndsWith("/hyperlink")) == 2, "round trip reuses hyperlink relationships without duplicates");

        // Direct formatting the writer cannot reproduce is named in otherFormatting.
        string other = Path.Combine(directory, "runs-other.docx");
        Data(await tools.CreateWord(other, new([new("paragraph", runs: [new("re"), new("d "), new("struck "), new("link", hyperlink: link)])])));
        Modify(other, "word/document.xml", x =>
        {
            foreach (var run in x.Descendants(W + "r").Where(r => r.Value is "re" or "d "))
                run.AddFirst(new XElement(W + "rPr", new XElement(W + "lang", new XAttribute(W + "val", "en-US")), new XElement(W + "color", new XAttribute(W + "val", "FF0000")), new XElement(W + "sz", new XAttribute(W + "val", "28"))));
            x.Descendants(W + "r").Single(r => r.Value == "struck ").AddFirst(new XElement(W + "rPr", new XElement(W + "strike")));
        });
        var otherRuns = Items(tools.ReadWord(other, includeRuns: true))[0].GetProperty("runs").GetRawText();
        var otherExpected = new List<Dictionary<string, object>>
        {
            new() { ["text"] = "red ", ["otherFormatting"] = new[] { "color", "sz" } },
            new() { ["text"] = "struck ", ["strike"] = true, ["otherFormatting"] = new[] { "strike" } },
            new() { ["text"] = "link", ["underline"] = true, ["hyperlink"] = link },
        };
        bool otherMatches = otherRuns == JsonSerializer.Serialize(otherExpected, Contract.OutputJson);
        Check(otherMatches, "otherFormatting flags colour/size and strike runs, merges identically flagged runs, keeps differently flagged runs apart and leaves Folira hyperlinks clean" + (otherMatches ? "" : " (actual " + otherRuns + ")"));

        string replaced = Path.Combine(directory, "runs-plain.docx");
        Data(await tools.EditWord(created, replaced, Revision(created), [new(L(2), new("paragraph", "No links now"))]));
        Check(!Part(replaced, "word/_rels/document.xml.rels").Root!.Elements().Any(r => ((string?)r.Attribute("Type"))!.EndsWith("/hyperlink")), "unused hyperlink relationships are pruned");

        string[] rejectedTargets = ["javascript:alert(1)", "file:///C:/synthetic.docx", "docs/relative.html", "https://example.invalid/has space", "ftp://example.invalid/x", "https://" + new string('a', 2048)];
        foreach (string target in rejectedTargets)
        {
            string output = Fresh(directory, "bad-link");
            Error(await tools.CreateWord(output, new([new("paragraph", runs: [new("x", hyperlink: target)])])), "invalid_input", "hyperlink target " + target[..Math.Min(target.Length, 32)]);
            Check(!File.Exists(output), "rejected hyperlink publishes no output");
        }
        var invalidBlocks = new (string Label, WordBlock Block)[]
        {
            ("text and runs together", new("paragraph", "x", runs: [new("y")])),
            ("runs on a table", new("table", rows: [["a"]], runs: [new("y")])),
            ("empty run list", new("paragraph", runs: [])),
            ("empty run text", new("paragraph", runs: [new("")])),
            ("combined runs above 64000 characters", new("paragraph", runs: [new(new string('a', 40000)), new(new string('b', 40000))])),
            ("more than 1000 runs", new("paragraph", runs: Enumerable.Range(0, 1001).Select(_ => new WordRun("r")).ToArray())),
        };
        foreach (var (label, block) in invalidBlocks)
        {
            string output = Fresh(directory, "bad-runs");
            Error(await tools.CreateWord(output, new([block])), "invalid_input", label);
            Check(!File.Exists(output), label + " publishes no output");
        }

        string fileLink = Path.Combine(directory, "runs-file-link.docx");
        File.Copy(created, fileLink);
        Modify(fileLink, "word/_rels/document.xml.rels", x => x.Root!.Elements().First(r => (string?)r.Attribute("Target") == link).SetAttributeValue("Target", "file:///C:/synthetic.docx"));
        Error(await tools.EditWord(fileLink, Fresh(directory, "file-link-edit"), Revision(fileLink), [new(L(3), new("paragraph", "x"))]), "unsupported_edit", "existing non-web hyperlink relationship");
        string externalImage = Path.Combine(directory, "runs-external-image.docx");
        File.Copy(created, externalImage);
        AddRelationship(externalImage, "image", "https://example.invalid/never-fetch.png", "externalImage", external: true);
        Error(await tools.EditWord(externalImage, Fresh(directory, "external-image-edit"), Revision(externalImage), [new(L(3), new("paragraph", "x"))]), "unsupported_edit", "other external relationships");
        string anchored = Path.Combine(directory, "runs-anchor.docx");
        File.Copy(created, anchored);
        Modify(anchored, "word/document.xml", x => x.Descendants(W + "p").Last().Add(new XElement(W + "hyperlink", new XAttribute(W + "anchor", "Section"), new XElement(W + "r", new XElement(W + "t", " internal")))));
        // Bookmark hyperlinks are preserved when untargeted (relaxed in the second Word wave).
        string anchorEdit = Fresh(directory, "anchor-edit");
        Data(await tools.EditWord(anchored, anchorEdit, Revision(anchored), [new(L(1), new("paragraph", "x"))]));
        Check(XNode.DeepEquals(Part(anchorEdit, "word/document.xml").Descendants(W + "p").Last(), Part(anchored, "word/document.xml").Descendants(W + "p").Last()), "an untargeted paragraph with a bookmark hyperlink is preserved node-for-node");
        var anchorRuns = Items(tools.ReadWord(anchored, includeRuns: true))[2].GetProperty("runs");
        Check(anchorRuns[1].GetProperty("unsupportedHyperlink").GetString()!.Contains("anchor"), "internal anchor hyperlinks are reported as unsupported runs");
    }

    // Goal 3: find_word_text and read_word_outline.
    static async Task SearchAndOutline(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "search.docx");
        Data(await tools.CreateWord(path, new(
        [
            new("title", "Search fixture"),
            new("heading", "Alpha needle section"),
            new("paragraph", "needle one, Needle two, NEEDLE three, needleneedle"),
            new("heading", "Beta", level: 2),
            new("table", rows: [["Key", "Value"], ["row needle", "x"]]),
            new("paragraph", new string('x', 300) + "needle" + new string('y', 300)),
        ])));
        var exact = Items(tools.FindWordText(path, "needle", contextChars: 10));
        var summary = exact[0];
        Check(summary.GetProperty("summary").GetBoolean() && summary.GetProperty("matchCount").GetInt32() == 6 && !summary.GetProperty("matchesTruncated").GetBoolean() && exact.GetArrayLength() == 7, "exact search counts every non-overlapping match");
        var cell = exact.EnumerateArray().Skip(1).Single(m => m.GetProperty("locator").GetString()!.Contains("/row/"));
        Check(cell.GetProperty("locator").GetString() == L(5) + "/row/2/cell/1/block/1" && cell.GetProperty("editLocator").GetString() == L(5), "table-cell matches return nested and top-level edit locators");
        var heading = exact[1];
        Check(heading.GetProperty("blockType").GetString() == "heading" && heading.GetProperty("headingLevel").GetInt32() == 1 && heading.GetProperty("locator").GetString() == L(2), "heading matches report heading level");
        var longMatch = exact[6];
        Check(longMatch.GetProperty("offset").GetInt32() == 300 && longMatch.GetProperty("before").GetString() == new string('x', 10) && longMatch.GetProperty("after").GetString() == new string('y', 10) && longMatch.GetProperty("textLength").GetInt32() == 606, "context is bounded to contextChars on each side");
        Check(Items(tools.FindWordText(path, "needle", "ignoreCase"))[0].GetProperty("matchCount").GetInt32() == 8, "case-insensitive search adds differently cased matches");
        Check(Items(tools.FindWordText(path, "absent text"))[0].GetProperty("matchCount").GetInt32() == 0, "missing text returns a zero-count summary");

        var truncated = Items(tools.FindWordText(path, "needle", maxMatches: 2));
        Check(truncated.GetArrayLength() == 3 && truncated[0].GetProperty("matchCount").GetInt32() == 6 && truncated[0].GetProperty("returnedMatches").GetInt32() == 2 && truncated[0].GetProperty("matchesTruncated").GetBoolean(), "maxMatches bounds results with explicit truncation metadata");
        var first = Data(tools.FindWordText(path, "needle", pageSize: 2)).GetProperty("result");
        string next = first.GetProperty("pagination").Next()!;
        var second = Items(tools.FindWordText(path, "needle", pageSize: 2, continuation: next));
        Check(first.GetProperty("pagination").GetProperty("hasMore").GetBoolean() && second.GetArrayLength() == 2 && second[0].GetProperty("offset").GetInt32() == 0 && second[0].GetProperty("locator").GetString() == L(3), "search pages continue with the shared pagination contract");
        Error(tools.FindWordText(path, "needle", pageSize: 2, continuation: next, match: "ignoreCase"), "invalid_cursor", "continuation reused with a changed query");

        Error(tools.FindWordText(path, ""), "invalid_input", "empty query");
        Error(tools.FindWordText(path, new string('q', 1001)), "invalid_input", "query above 1000 characters");
        Error(tools.FindWordText(path, "needle", "regex"), "invalid_input", "unsupported match mode");
        Error(tools.FindWordText(path, "needle", contextChars: 501), "invalid_input", "context above 500 characters");
        Error(tools.FindWordText(path, "needle", maxMatches: 0), "invalid_input", "zero maxMatches");
        Error(tools.FindWordText(path, "needle", scope: "everything"), "invalid_input", "unknown scope");

        var outline = Items(tools.ReadWordOutline(path));
        Check(outline[0].GetProperty("bodyBlocks").GetInt32() == 6 && outline[0].GetProperty("headingCount").GetInt32() == 2 && outline.GetArrayLength() == 3, "outline lists headings only with a summary");
        Check(outline[1].GetProperty("block").GetInt32() == 2 && outline[1].GetProperty("level").GetInt32() == 1 && outline[1].GetProperty("text").GetString() == "Alpha needle section" && outline[2].GetProperty("block").GetInt32() == 4 && outline[2].GetProperty("level").GetInt32() == 2, "outline entries carry block numbers and levels");
        Check(Items(tools.ReadWordOutline(path, maxLevel: 1)).GetArrayLength() == 2, "outline maxLevel filters deeper headings");
        Error(tools.ReadWordOutline(path, maxLevel: 0), "invalid_input", "outline maxLevel 0");

        // Search results feed edits: insert after the table found through its cell match.
        string edited = Path.Combine(directory, "search-edited.docx");
        Data(await tools.EditWord(path, edited, Revision(path), [new(cell.GetProperty("editLocator").GetString()!, action: "insertAfter", blocks: [new("paragraph", "After the table")])]));
        Check(Texts(tools, edited)[5] == "After the table" && Texts(tools, edited)[4] == "<table>", "editLocator from a search result drives an insertion next to a table");
    }

    // Goal 4: heading detection through basedOn chains, cycle-safe and depth-bounded.
    static async Task InheritedHeadings(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "inherited.docx");
        string[] names = ["p-custom", "p-deep", "p-cycle", "p-self", "p-chain", "p-body", "p-orphan", "p-direct", "p-short", "p-tabs"];
        Data(await tools.CreateWord(path, new(names.Select(n => new WordBlock("paragraph", n)).ToArray())));
        XElement Style(string id, string? basedOn, int? outline = null, string type = "paragraph")
            => new(W + "style", new XAttribute(W + "type", type), new XAttribute(W + "styleId", id),
                basedOn is null ? null : new XElement(W + "basedOn", new XAttribute(W + "val", basedOn)),
                outline is null ? null : new XElement(W + "pPr", new XElement(W + "outlineLvl", new XAttribute(W + "val", outline))));
        Modify(path, "word/styles.xml", x =>
        {
            x.Root!.Add(Style("CustomHeading", "Heading2"), Style("DeepCustom", "CustomHeading"), Style("CycleA", "CycleB"), Style("CycleB", "CycleA"),
                Style("SelfLoop", "SelfLoop"), Style("BodyOverride", "Heading1", 9), Style("Orphan", "DoesNotExist"), Style("Short0", "Heading1"),
                Style("Heading1", null, 3, "character"));
            for (int i = 0; i < 20; i++)
                x.Root.Add(Style("Chain" + i, i == 19 ? "Heading1" : "Chain" + (i + 1)));
        });
        string[] styles = ["CustomHeading", "DeepCustom", "CycleA", "SelfLoop", "Chain0", "BodyOverride", "Orphan", "Heading1", "Short0", "Normal"];
        Modify(path, "word/document.xml", x =>
        {
            var paragraphs = x.Descendants(W + "p").ToArray();
            for (int i = 0; i < paragraphs.Length; i++)
            {
                var properties = new XElement(W + "pPr", new XElement(W + "pStyle", new XAttribute(W + "val", styles[i])));
                if (names[i] == "p-direct")
                    properties.Add(new XElement(W + "outlineLvl", new XAttribute(W + "val", 9)));
                if (names[i] == "p-tabs")
                    properties.AddFirst(new XElement(W + "tabs", new XElement(W + "tab", new XAttribute(W + "val", "left"), new XAttribute(W + "pos", 720))));
                paragraphs[i].AddFirst(properties);
            }
        });
        var blocks = Items(tools.ReadWord(path)).EnumerateArray().ToDictionary(b => b.GetProperty("text").GetString()!);
        int? Level(string name) => blocks[name].GetProperty("type").GetString() == "heading" ? blocks[name].GetProperty("headingLevel").GetInt32() : null;
        // The lean default omits an empty unsupported list.
        bool Marked(string name, string marker) => blocks[name].TryGetProperty("unsupported", out var markers) && markers.EnumerateArray().Any(u => u.GetString() == marker);
        Check(Level("p-custom") == 2 && Level("p-deep") == 2 && Level("p-short") == 1, "custom styles derived from Heading N are headings");
        Check(Level("p-cycle") is null && Marked("p-cycle", WordReader.StyleCycle) && Level("p-self") is null && Marked("p-self", WordReader.StyleCycle), "cyclic basedOn chains are reported, not guessed");
        Check(Level("p-chain") is null && Marked("p-chain", WordReader.StyleDepth), "basedOn chains deeper than 16 styles are reported");
        Check(Level("p-body") is null && Level("p-orphan") is null && !Marked("p-orphan", WordReader.StyleCycle) && Level("p-direct") is null, "explicit body-text levels and missing bases do not create headings");
        Check(blocks.ContainsKey("p-tabs") && Level("p-tabs") is null, "tab stops in paragraph properties are not read as tab characters");
        var outline = Items(tools.ReadWordOutline(path));
        Check(outline[0].GetProperty("headingCount").GetInt32() == 3 && outline[0].GetProperty("unresolvedStyleChains").GetInt32() == 3, "outline follows inherited headings and counts unresolved chains");
    }

    // Goal 5: headers, footers, footnotes, endnotes and comments, read-only.
    static async Task RelatedParts(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "parts.docx");
        Data(await tools.CreateWord(path, new(
        [
            new("heading", "Intro"),
            new("paragraph", "Body with footnote"),
            new("table", rows: [["Cell with endnote", "x"], ["a", "b"]]),
            new("paragraph", "Commented paragraph"),
            new("paragraph", "Plain paragraph"),
        ], header: "Synthetic header", footer: "Synthetic footer", pageNumbers: true)));
        Modify(path, "word/document.xml", x =>
        {
            var body = x.Root!.Element(W + "body")!.Elements().ToArray();
            body[1].Add(new XElement(W + "r", new XElement(W + "footnoteReference", new XAttribute(W + "id", 1))));
            body[2].Descendants(W + "p").First().Add(new XElement(W + "r", new XElement(W + "endnoteReference", new XAttribute(W + "id", 1))));
            var run = body[3].Element(W + "r")!;
            run.AddBeforeSelf(new XElement(W + "commentRangeStart", new XAttribute(W + "id", 0)));
            run.AddAfterSelf(new XElement(W + "commentRangeEnd", new XAttribute(W + "id", 0)), new XElement(W + "r", new XElement(W + "commentReference", new XAttribute(W + "id", 0))));
        });
        XElement Note(string name, int id, string? type, string text)
            => new(W + name, new XAttribute(W + "id", id), type is null ? null : new XAttribute(W + "type", type),
                new XElement(W + "p", new XElement(W + "r", type is null ? new XElement(W + "t", text) : new XElement(W + "separator"))));
        string wordml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        AddPart(path, "word/footnotes.xml", new XElement(W + "footnotes", new XAttribute(XNamespace.Xmlns + "w", W),
            Note("footnote", -1, "separator", ""), Note("footnote", 0, "continuationSeparator", ""), Note("footnote", 1, null, "Synthetic footnote text")),
            wordml + "footnotes+xml", "footnotes", "notes1");
        AddPart(path, "word/endnotes.xml", new XElement(W + "endnotes", new XAttribute(XNamespace.Xmlns + "w", W),
            Note("endnote", -1, "separator", ""), Note("endnote", 1, null, "Synthetic endnote text")),
            wordml + "endnotes+xml", "endnotes", "notes2");
        AddPart(path, "word/comments.xml", new XElement(W + "comments", new XAttribute(XNamespace.Xmlns + "w", W),
            new XElement(W + "comment", new XAttribute(W + "id", 0), new XAttribute(W + "author", "Synthetic Reviewer"), new XAttribute(W + "initials", "SR"), new XAttribute(W + "date", "2026-12-01T10:00:00Z"),
                new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "Please verify")))),
            new XElement(W + "comment", new XAttribute(W + "id", 1), new XAttribute(W + "author", "Second Reviewer"),
                new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "Orphan comment"))), new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", new string('x', 700)))))),
            wordml + "comments+xml", "comments", "comments1");
        XNamespace w15 = "http://schemas.microsoft.com/office/word/2012/wordml";
        AddPart(path, "word/commentsExtended.xml", new XElement(w15 + "commentsEx", new XAttribute(XNamespace.Xmlns + "w15", w15)),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml", "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", "commentsEx1");
        string revision = Revision(path);

        var items = Items(tools.ReadWordParts(path, format: "detailed"));
        var summary = items[0];
        Check(summary.GetProperty("headers").GetInt32() == 1 && summary.GetProperty("footers").GetInt32() == 1 && summary.GetProperty("footnotes").GetInt32() == 1 && summary.GetProperty("endnotes").GetInt32() == 1 && summary.GetProperty("comments").GetInt32() == 2 && summary.GetProperty("skippedNoteSeparators").GetInt32() == 3 && summary.GetProperty("unsupportedParts").GetInt32() == 0, "related-part summary counts content and skipped separators");
        JsonElement Item(string kind, string? id = null) => items.EnumerateArray().Skip(1).Single(i => i.GetProperty("kind").GetString() == kind && (id is null || i.GetProperty("id").GetString() == id));
        var header = Item("header");
        Check(header.GetProperty("blocks")[0].GetProperty("text").GetString() == "Synthetic header" && header.GetProperty("references")[0].GetProperty("section").GetInt32() == 1 && header.GetProperty("references")[0].GetProperty("type").GetString() == "default", "header text with section reference");
        Check(Item("footer").GetProperty("blocks")[0].GetProperty("text").GetString()!.StartsWith("Synthetic footer") && Item("footer").GetProperty("blocks")[0].GetProperty("locator").GetString() == "word/footer1.xml#block/1", "footer text with part-scoped locator");
        var footnote = Item("footnote", "1");
        Check(footnote.GetProperty("anchors")[0].GetString() == L(2) && footnote.GetProperty("blocks")[0].GetProperty("text").GetString() == "Synthetic footnote text", "footnote text anchored to its main-body block");
        Check(Item("endnote", "1").GetProperty("anchors")[0].GetString() == L(3) + "/row/1/cell/1/block/1", "endnote anchored inside a table cell");
        var comment = Item("comment", "0");
        Check(comment.GetProperty("author").GetString() == "Synthetic Reviewer" && comment.GetProperty("initials").GetString() == "SR" && comment.GetProperty("date").GetString() == "2026-12-01T10:00:00Z" && comment.GetProperty("anchors").GetArrayLength() == 1 && comment.GetProperty("anchors")[0].GetString() == L(4) && comment.GetProperty("blocks")[0].GetProperty("text").GetString() == "Please verify", "comment author/date/text anchored to its main-body block");
        Check(Item("comment", "1").GetProperty("anchors").GetArrayLength() == 0 && Item("comment", "1").GetProperty("anchorStatus").GetString()!.StartsWith("no anchor"), "comment without a body anchor says so");
        Check(!items.EnumerateArray().Skip(1).Any(i => i.GetProperty("kind").GetString() == "unsupported") && summary.GetProperty("commentThreads").GetProperty("status").GetString() == "partial" && !comment.TryGetProperty("resolved", out _), "comments without a commentsExtended entry are counted and state no resolved value");

        var lean = Items(tools.ReadWordParts(path, ["comment"]));
        Check(lean.GetArrayLength() == 3, "kinds filter selects comments only");
        Check(lean[1].GetRawText() == "{\"kind\":\"comment\",\"id\":\"0\",\"author\":\"Synthetic Reviewer\",\"date\":\"2026-12-01T10:00:00Z\",\"anchors\":[\"" + L(4) + "\"],\"text\":\"Please verify\"}", "a lean comment is its author, date, anchor and text: " + lean[1].GetRawText());
        Check(lean[2].GetProperty("text").GetString()!.StartsWith("Orphan comment\nxxx", StringComparison.Ordinal) && lean[2].GetProperty("text").GetString()!.Length == 603 && lean[2].GetProperty("clipped").GetProperty("textLength").GetInt32() == 715 && lean[2].TryGetProperty("anchorStatus", out _),
            "a long comment is cut with its full length stated, and one without an anchor says so");
        Check(Items(tools.ReadWordParts(path, ["header"], includeRuns: true))[1].GetProperty("blocks")[0].GetProperty("runs")[0].GetProperty("text").GetString() == "Synthetic header", "related-part blocks support includeRuns");
        Error(tools.ReadWordParts(path, ["bogus"]), "invalid_input", "unknown related-part kind");
        Error(tools.ReadWordParts(path, []), "invalid_input", "empty kinds");

        var body = Data(tools.ReadWord(path));
        Check(body.GetProperty("result").GetProperty("items").GetArrayLength() == 5 && !body.GetProperty("result").TryGetProperty("limitations", out _) &&
            System.Reflection.CustomAttributeExtensions.GetCustomAttribute<System.ComponentModel.DescriptionAttribute>(typeof(Tools).GetMethod(nameof(Tools.Read))!)!.Description.Contains("part comments, headers, footers, notes"),
            "main-body read stays separate from related parts; the read description names its part values");
        Check(Items(tools.FindWordText(path, "Synthetic footnote"))[0].GetProperty("matchCount").GetInt32() == 0, "body-scope search excludes related parts");
        var all = Items(tools.FindWordText(path, "Synthetic", scope: "all"));
        Check(all.EnumerateArray().Skip(1).Any(m => m.GetProperty("locator").GetString() == "word/footnotes.xml#footnote/1/block/1" && m.GetProperty("area").GetString() == "footnote" && m.GetProperty("editLocator").ValueKind == JsonValueKind.Null), "all-scope search returns read-only related-part locators");

        // Notes/comments parts are preserved; their anchors keep the anchoring blocks refused.
        string preserved = Fresh(directory, "parts-edit");
        Data(await tools.EditWord(path, preserved, revision, [new(L(5), new("paragraph", "x"))]));
        Check(new[] { "word/footnotes.xml", "word/endnotes.xml", "word/comments.xml", "word/commentsExtended.xml" }.All(p => Part(preserved, p).ToString() == Part(path, p).ToString()) && Texts(tools, preserved)[4] == "x", "editing beside notes/comments parts preserves those parts");
        string refused = Fresh(directory, "parts-anchor-edit");
        Error(await tools.EditWord(path, refused, revision, [new(L(4), new("paragraph", "x"))]), "unsupported_edit", "replacing the block that anchors a comment");
        Error(await tools.EditWord(path, refused, revision, [new(L(2), action: "delete")]), "unsupported_edit", "deleting the block that anchors a footnote");
        Check(!File.Exists(refused) && Revision(path) == revision, "related-part reads and refused edit leave the source unchanged");

        string missing = Path.Combine(directory, "parts-missing.docx");
        File.Copy(path, missing);
        AddRelationship(missing, "footer", "footer9.xml", "missingFooter");
        var missingItems = Items(tools.ReadWordParts(missing, ["unsupported"]));
        Check(missingItems.EnumerateArray().Any(i => i.TryGetProperty("reason", out var r) && r.GetString()!.Contains("missing")), "missing related part reported instead of failing the read");
        Check(missingItems[0].GetProperty("unsupportedParts").GetInt32() == 1 && missingItems[0].GetProperty("unsupported")[0].GetString() == "footer", "summary names the unsupported parts");
        await CommentThreads(tools, directory);
    }

    static async Task Protocol(string directory)
    {
        var start = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira Word test", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
        var list = await client.ListToolsAsync();
        Check(new[] { "search", "inspect", "read", "edit_word", "read_word_image" }.All(n => list.Any(t => t.Name == n)) && !list.Any(t => t.Name is "find_word_text" or "read_word_outline" or "read_word_parts" or "read_word"), "official SDK discovers Word tools under the merged read names only");
        string editSchema = list.Single(t => t.Name == "edit_word").JsonSchema.ToString();
        string createSchema = list.Single(t => t.Name == "create_word").JsonSchema.ToString();
        Check(editSchema.Contains("\"action\"") && editSchema.Contains("\"blocks\"") && createSchema.Contains("\"runs\"") && createSchema.Contains("\"hyperlink\""), "schemas expose edit actions and inline runs");

        string path = Path.Combine(directory, "sdk-word.docx");
        Data(await client.CallToolAsync("create_word", new Dictionary<string, object?>
        {
            ["outputPath"] = path,
            ["document"] = new { blocks = new object[] { new { type = "paragraph", text = "First" }, new { type = "paragraph", runs = new object[] { new { text = "Bold", bold = true }, new { text = " link", hyperlink = "https://example.invalid/sdk" } } } } }
        }));
        string revision = Revision(path), output = Path.Combine(directory, "sdk-word-edited.docx");
        Data(await client.CallToolAsync("edit_word", new Dictionary<string, object?>
        {
            ["path"] = path,
            ["outputPath"] = output,
            ["expectedRevision"] = revision,
            ["edits"] = new object[]
            {
                new { locator = L(1), replacement = new { type = "paragraph", text = "Legacy replace shape" } },
                new { locator = L(2), action = "insertAfter", blocks = new[] { new { type = "paragraph", text = "Inserted over JSON" } } },
            }
        }));
        var read = Data(await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = output, ["includeRuns"] = true })).GetProperty("result").GetProperty("items");
        Check(read.GetArrayLength() == 3 && read[0].GetProperty("text").GetString() == "Legacy replace shape" && read[2].GetProperty("text").GetString() == "Inserted over JSON" && read[1].GetProperty("runs")[1].GetProperty("hyperlink").GetString() == "https://example.invalid/sdk", "JSON edits keep the legacy shape and accept actions and runs");

        // otherFormatting is read-only: a read run passed back over JSON binds with the
        // field ignored (unknown members are skipped), and nothing of it is written.
        string echoed = Path.Combine(directory, "sdk-word-echo.docx");
        Data(await client.CallToolAsync("edit_word", new Dictionary<string, object?>
        {
            ["path"] = output,
            ["outputPath"] = echoed,
            ["expectedRevision"] = Revision(output),
            ["edits"] = new object[] { new { locator = L(1), replacement = new { type = "paragraph", runs = new object[] { new { text = "Red", bold = true, otherFormatting = new[] { "color", "sz" } } } } } },
        }));
        var echoedRuns = Data(await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = echoed, ["includeRuns"] = true })).GetProperty("result").GetProperty("items")[0].GetProperty("runs").GetRawText();
        Check(echoedRuns == "[{\"text\":\"Red\",\"bold\":true}]", "edit_word ignores read-only otherFormatting on input runs");
    }
}
