using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using static Folira.WordSyntheticFixtures;

namespace Folira;

// Second Word feature wave: editing Word-saved documents, in-place text replacement,
// template fill, table-cell edits, tracked-change reading and hyperlink previews.
// Direct-only by default; --office adds Word-saved fixtures and native previews.
public static partial class WordEditingVerification
{
    static readonly XNamespace W = ReadingPackage.W;

    static void Check(bool condition, string label)
    {
        if (!condition)
            throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static string Revision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

    static JsonElement Data(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        if (result.IsError == true)
            throw new InvalidOperationException(doc.RootElement.ToString());
        return doc.RootElement.GetProperty("data").Clone();
    }

    static JsonElement Items(CallToolResult result) => Data(result).GetProperty("result").GetProperty("items");

    /// <summary>Checks the error code and, when given, a fragment of its message; returns the error.</summary>
    static JsonElement Error(CallToolResult result, string code, string label, string? fragment = null)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        var root = doc.RootElement.Clone();
        string? actual = result.IsError == true ? root.GetProperty("error").GetProperty("code").GetString() : "success";
        string message = result.IsError == true ? root.GetProperty("error").GetProperty("message").GetString()! : "";
        bool ok = actual == code && (fragment is null || message.Contains(fragment, StringComparison.OrdinalIgnoreCase));
        Check(ok, $"{label} refused with {code}" + (ok ? "" : $" (actual {actual}: {root})"));
        return root.GetProperty(result.IsError == true ? "error" : "data");
    }

    static string L(int block) => "word/document.xml#body/block/" + block;

    static string Fresh(string directory, string name) => Path.Combine(directory, name + "-" + Guid.NewGuid().ToString("N")[..8] + ".docx");

    static XDocument Part(string path, string name)
    {
        using var zip = ReadingPackage.Open(path);
        return ReadingPackage.Load(zip, name);
    }

    static string[] Texts(Tools tools, string path)
        => Items(tools.ReadWord(path, count: 1000)).EnumerateArray()
            .Select(i => i.TryGetProperty("text", out var t) ? t.GetString()! : "<" + i.GetProperty("type").GetString() + ">").ToArray();

    static Dictionary<string, byte[]> Entries(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        return zip.Entries.ToDictionary(e => e.FullName, e =>
        {
            using var stream = e.Open();
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            return memory.ToArray();
        });
    }

    /// <summary>
    /// Every part except document.xml and <paramref name="changedParts"/> is byte-identical;
    /// the document root attributes are unchanged and every body child other than the
    /// <paramref name="targeted"/> blocks (1-based) appears in order, node-for-node equal.
    /// </summary>
    static void Preserved(string source, string output, int[] targeted, string label, params string[] changedParts)
    {
        var before = Entries(source);
        var after = Entries(output);
        var changed = changedParts.Append("word/document.xml").ToHashSet(StringComparer.Ordinal);
        var differing = before.Where(p => !changed.Contains(p.Key) && !(after.TryGetValue(p.Key, out var b) && b.AsSpan().SequenceEqual(p.Value))).Select(p => p.Key).ToArray();
        Check(differing.Length == 0, label + ": untouched parts byte-identical" + (differing.Length == 0 ? "" : " (differs: " + string.Join(", ", differing) + ")"));
        var a = Part(source, "word/document.xml").Root!;
        var c = Part(output, "word/document.xml").Root!;
        Check(a.Attributes().Select(x => x.ToString()).SequenceEqual(c.Attributes().Select(x => x.ToString())), label + ": document root namespaces and mc:Ignorable unchanged");
        var kept = a.Element(W + "body")!.Elements().Where((e, i) => !targeted.Contains(i + 1)).ToList();
        int matched = 0;
        foreach (var e in c.Element(W + "body")!.Elements())
            if (matched < kept.Count && XNode.DeepEquals(e, kept[matched]))
                matched++;
        Check(matched == kept.Count, $"{label}: {kept.Count} untargeted body blocks node-for-node equal and in order");
    }

    public static async Task RunAsync(Tools tools, string directory)
    {
        await WordSavedStructure(tools, directory);
        await TextReplacement(tools, directory);
        await TemplateFill(tools, directory);
        await LocalizedStyles(tools, directory);
        await Breaks(tools, directory);
        await InlineBoundaries(tools, directory);
        await AdjacentTables(tools, directory);
        await ControlPlaceholders(tools, directory);
        await TableCells(tools, directory);
        await TrackedChanges(tools, directory);
        await PreviewPrecheck(tools, directory);
        await Protocol(directory);
    }

    // Goal 1: documents with Word-saved structure stay editable outside the structures.
    static async Task WordSavedStructure(Tools tools, string directory)
    {
        string like = Path.Combine(directory, "word-like.docx");
        Create(like);
        string revision = Revision(like);
        var texts = Texts(tools, like);
        Check(texts.Length == BlockCount && texts[Beta - 1] == "Beta paragraph for targeted edits." && texts[Control - 1] == "<unsupported>", "Word-like fixture reads with the expected block layout");
        Check(texts[TextBox - 1] == "Text box contentZeta paragraph anchoring a text box.", "text box text is read once, without its mc:Fallback duplicate");

        // Replace, delete and insert beside Word structures; everything else is preserved.
        string replaced = Fresh(directory, "like-replace");
        Data(await tools.EditWord(like, replaced, revision, [new(L(Beta), new("paragraph", "Beta replaced"))]));
        Check(Texts(tools, replaced)[Beta - 1] == "Beta replaced", "replace a plain paragraph of a Word-like document");
        Preserved(like, replaced, [Beta], "replace beside TOC, notes, comments, revisions, content control, text box and sections");

        string inert = Fresh(directory, "like-inert");
        Data(await tools.EditWord(like, inert, revision,
        [
            new(L(Alpha), action: "delete"),
            new(L(TextBox), new("paragraph", "Text box paragraph replaced")),
            new(L(Picture), new("paragraph", "Picture replaced")),
            new(L(Link), new("paragraph", "Link replaced")),
            new(L(Table), new("paragraph", "Table replaced")),
        ]));
        Check(Texts(tools, inert).Length == BlockCount - 1, "blocks with proofErr, _GoBack, rendered page breaks, drawings, a text box, hyperlinks and tblPrEx can be replaced or deleted");
        Preserved(like, inert, [Alpha, TextBox, Picture, Link, Table], "inert Word markup removed with its block only", "word/_rels/document.xml.rels");
        Check(!Part(inert, "word/_rels/document.xml.rels").Root!.Elements().Any(r => ((string?)r.Attribute("Type"))!.EndsWith("/hyperlink")) && Part(inert, "word/_rels/document.xml.rels").Root!.Elements().Count() == Part(like, "word/_rels/document.xml.rels").Root!.Elements().Count() - 1, "only the now-unused hyperlink relationship is pruned");

        string inserted = Fresh(directory, "like-insert");
        Data(await tools.EditWord(like, inserted, revision,
        [
            new(L(TocFirst), action: "insertBefore", blocks: [new("paragraph", "Before the TOC")]),
            new(L(TocEnd), action: "insertAfter", blocks: [new("paragraph", "After the TOC")]),
            new(L(Control), action: "insertAfter", blocks: [new("paragraph", "After the control")]),
            new(L(SectionBreak), action: "insertAfter", blocks: [new("paragraph", "Start of section two")]),
            new(L(Details), action: "insertAfter", blocks: [new("bullet", "New bullet")]),
        ]));
        var after = Texts(tools, inserted);
        Check(after[TocFirst - 1] == "Before the TOC" && after[TocEnd + 1] == "After the TOC" && after[^1] == "New bullet", "insertions next to field, content-control and section boundaries");
        Preserved(like, inserted, [], "insertions keep every original block", "word/numbering.xml", "[Content_Types].xml", "word/_rels/document.xml.rels");
        var numbering = Part(inserted, "word/numbering.xml").Root!.Elements().Select(e => e.Name.LocalName).ToArray();
        Check(numbering[^1] == "numIdMacAtCleanup" && numbering.Count(n => n == "num") == 2 && Array.IndexOf(numbering, "abstractNum") < Array.IndexOf(numbering, "num"), "new list numbering keeps the schema order before numIdMacAtCleanup");

        var refusals = new (string Label, WordEdit Edit, string Fragment)[]
        {
            ("heading holding a _Toc bookmark", new(L(Overview), new("paragraph", "x")), "bookmark"),
            ("TOC paragraph opening the field", new(L(TocFirst), new("paragraph", "x")), "field"),
            ("TOC entry inside the field", new(L(TocSecond), action: "delete"), "field"),
            ("insertion inside the TOC field", new(L(TocSecond), action: "insertBefore", blocks: [new("paragraph", "x")]), "field"),
            ("paragraph anchoring a footnote and endnote", new(L(Notes), new("paragraph", "x")), "footnote"),
            ("paragraph anchoring a comment", new(L(Commented), action: "delete"), "comment"),
            ("paragraph with tracked revisions", new(L(Revised), new("paragraph", "x")), "tracked revisions"),
            ("paragraph holding a multi-block bookmark start", new(L(SpanStart), action: "delete"), "bookmark"),
            ("insertion inside a multi-block bookmark", new(L(SpanEnd), action: "insertBefore", blocks: [new("paragraph", "x")]), "bookmark range"),
            ("block-level content control", new(L(Control), new("paragraph", "x")), "only paragraphs and tables"),
            ("paragraph carrying a section break", new(L(SectionBreak), action: "delete"), "section break"),
        };
        foreach (var (label, edit, fragment) in refusals)
        {
            string output = Fresh(directory, "like-refused");
            Error(await tools.EditWord(like, output, revision, [edit]), "unsupported_edit", label, fragment);
            Check(!File.Exists(output), label + " publishes no output");
        }

        // Markup that is not recognised, data-bound controls and picture hyperlinks.
        string[] Blocks(int at, string block) => [.. BodyBlocks.Take(at - 1), block, .. BodyBlocks.Skip(at - 1)];
        string unknown = Path.Combine(directory, "like-unknown.docx");
        Create(unknown, blocks: Blocks(Beta, "<w:p><w:r><w:t>Unknown markup</w:t></w:r><x:mark xmlns:x=\"urn:synthetic:extension\"/></w:p>"));
        Error(await tools.EditWord(unknown, Fresh(directory, "unknown"), Revision(unknown), [new(L(Beta), new("paragraph", "x"))]), "unsupported_edit", "paragraph with unrecognised markup", "unrecognised markup");
        string beside = Fresh(directory, "unknown-beside");
        Data(await tools.EditWord(unknown, beside, Revision(unknown), [new(L(Beta + 1), new("paragraph", "x"))]));
        Preserved(unknown, beside, [Beta + 1], "unrecognised markup outside the target is preserved");
        string bound = Path.Combine(directory, "like-bound.docx");
        Create(bound, blocks: Blocks(Beta, "<w:p><w:sdt><w:sdtPr><w:dataBinding w:xpath=\"/b:Sources\" w:storeItemID=\"{00000000-0000-0000-0000-000000000003}\"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Bound</w:t></w:r></w:sdtContent></w:sdt></w:p>"));
        Error(await tools.EditWord(bound, Fresh(directory, "bound"), Revision(bound), [new(L(Beta), new("paragraph", "x"))]), "unsupported_edit", "paragraph with a data-bound content control", "content control");
        string pictureLink = Path.Combine(directory, "like-picture-link.docx");
        Create(pictureLink, blocks: BodyBlocks.Select((b, i) => i == Picture - 1 ? b.Replace("name=\"Picture 1\"/>", "name=\"Picture 1\"><a:hlinkClick xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" r:id=\"rId11\"/></wp:docPr>") : b));
        Error(await tools.EditWord(pictureLink, Fresh(directory, "picture-link"), Revision(pictureLink), [new(L(Beta), new("paragraph", "x"))]), "unsupported_edit", "hyperlink relationship also used by a picture", "External relationships");

        // Document-wide refusals.
        string tracked = Path.Combine(directory, "like-tracked.docx");
        Create(tracked, trackChanges: true);
        Error(await tools.EditWord(tracked, Fresh(directory, "tracked"), Revision(tracked), [new(L(Beta), new("paragraph", "x"))]), "unsupported_edit", "document with Track Changes on", "Track Changes");
        foreach (var (name, content, fragment) in new[]
        {
            ("word/vbaProject.bin", "macro", "Unsupported package part"),
            ("word/_rels/settings.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate\" Target=\"file:///C:/synthetic.dotm\" TargetMode=\"External\"/></Relationships>", "Unsupported package part"),
            ("word/embeddings/oleObject1.bin", "ole", "Unsupported package part"),
        })
        {
            string package = Path.Combine(directory, "like-" + Path.GetFileNameWithoutExtension(name) + ".docx");
            File.Copy(like, package);
            using (var zip = ZipFile.Open(package, ZipArchiveMode.Update))
            using (var writer = new StreamWriter(zip.CreateEntry(name).Open()))
                writer.Write(content);
            Error(await tools.EditWord(package, Fresh(directory, "package"), Revision(package), [new(L(Beta), new("paragraph", "x"))]), "unsupported_edit", "package with " + name, fragment);
        }

        // Templates: appending keeps everything; layout changes on two sections are refused.
        string appended = Fresh(directory, "like-template");
        Data(await tools.CreateWord(appended, new([new("paragraph", "Appended to a Word-like template")]), like, revision));
        Check(Texts(tools, appended)[^1] == "Appended to a Word-like template", "create_word appends to a Word-like template");
        Preserved(like, appended, [], "template append", "word/styles.xml", "[Content_Types].xml");
        Error(await tools.CreateWord(Fresh(directory, "like-template-footer"), new([new("paragraph", "x")], footer: "New footer"), like, revision), "unsupported_edit", "template footer change on a two-section document", "single-section");

        // Same-copy revision keeps the exact checkpoint.
        string work = Path.Combine(directory, "like-work.docx");
        Data(await tools.CreateWorkingCopy(like, work, revision));
        var revised = Data(await tools.EditWord(work, work, revision, [new(L(Beta), action: "delete")], true));
        Check(Revision(revised.GetProperty("checkpoint").GetProperty("path").GetString()!) == revision && Revision(like) == revision, "same-copy edit of a Word-like document retains the exact checkpoint and leaves the source unchanged");
        Check(Data(tools.ReadWordParts(like)).GetProperty("result").GetProperty("items")[0].GetProperty("comments").GetInt32() == 1, "related parts of the Word-like fixture stay readable");
    }

    // --office: documents actually saved by Word.
    public static async Task OfficeAsync(string directory)
    {
        string fixtures = Path.Combine(directory, "word-saved");
        var files = WordSavedFixtures.Generate(fixtures);
        Check(files.Count == WordSavedFixtures.Variants.Length, "owned Word saved every synthetic fixture and quit");
        using var tools = new Tools(new FilePolicy([directory]));
        var edited = new List<string>();
        foreach (var (variant, path) in files)
        {
            var texts = Texts(tools, path);
            int alpha = Array.FindIndex(texts, t => t.StartsWith("Alpha paragraph", StringComparison.Ordinal)) + 1;
            string output = Path.Combine(fixtures, "edited-" + variant + ".docx");
            var result = await tools.EditWord(path, output, Revision(path), [new(L(alpha), new("paragraph", "Alpha replaced in a Word-saved document"))]);
            if (variant == "revisions")
            {
                Error(result, "unsupported_edit", "Word-saved document with Track Changes on", "Track Changes");
                continue;
            }
            Data(result);
            Check(Texts(tools, output)[alpha - 1] == "Alpha replaced in a Word-saved document", $"Word-saved {variant}: plain paragraph replaced");
            Preserved(path, output, [alpha], $"Word-saved {variant}");
            edited.Add(output);
        }
        var reopened = WordSavedFixtures.Reopen(edited);
        Check(reopened.Count == edited.Count && reopened.Values.All(n => n > 60), $"owned Word reopens all {edited.Count} Folira-edited Word-saved documents without repair");
        var tracked = Items(tools.ReadWord(files["revisions"], includeRevisions: true)).EnumerateArray().Where(b => b.TryGetProperty("revisions", out _)).ToArray();
        var types = tracked.SelectMany(b => b.GetProperty("revisions").EnumerateArray().Select(r => r.GetProperty("type").GetString())).ToArray();
        Check(types.Contains("insertion") && types.Contains("deletion") && tracked.Any(b => b.GetProperty("acceptedText").GetString()!.Contains("Inserted with tracking") && !b.GetProperty("originalText").GetString()!.Contains("Inserted with tracking"))
            && tracked.All(b => b.GetProperty("revisions").EnumerateArray().All(r => r.GetProperty("date").GetString() is not null)), "Word-saved tracked insertion and deletion are reported with dates and both text views");
        await NativePreview(tools, directory, Path.Combine(fixtures, "edited-hyperlink.docx"));
        string everything = files["everything"];
        var all = Texts(tools, everything);
        int Find(string prefix) => Array.FindIndex(all, t => t.Contains(prefix, StringComparison.Ordinal)) + 1;
        foreach (var (label, block, fragment) in new[]
        {
            ("Word-saved heading with _Toc bookmark", Find("Overview"), "bookmark"),
            ("Word-saved paragraph with notes, comment, bookmark and text box", Find("paragraph carrying structures"), ""),
            ("Word-saved paragraph with a tracked insertion", Find("Beta paragraph"), "tracked revisions"),
            ("Word-saved section-break paragraph", Find("Second section starts"), "section break"),
        })
            Error(await tools.EditWord(everything, Fresh(fixtures, "refused"), Revision(everything), [new(L(block), new("paragraph", "x"))]), "unsupported_edit", label, fragment == "" ? null : fragment);
    }
}
