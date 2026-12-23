using System.IO.Compression;
using System.Text;
using System.Text.Json;

namespace Folira;

// Imported content (w:altChunk): an HTML page or Word document stored as a part, which Word
// merges into the body when it opens the file. Web applications write whole letters this way.
public static partial class ReadingVerification
{
    static async Task WordImportsAsync(string directory, Tools tools)
    {
        const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz8AAAAASUVORK5CYII=";
        const string ns = "xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'";
        const string relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk";
        string html = "<html><head><title>x</title><style>p{color:red}</style></head><body><h1>Assessment letter</h1><p>Dear <b>Budi</b> &amp; team</p><ul><li>First point</li></ul>"
            + $"<table><tr><td>Score</td><td>90</td></tr></table><p><img src='data:image/png;base64,{png}' alt='Seal'></p></body></html>";
        // An imported Word document with a heading, and an altChunk of its own that is not followed.
        string inner = await NumberedDocument(tools, Path.Combine(directory, "import-inner.docx"), NumberedParagraph("Annex", style: "Head1") + NumberedParagraph("Annex text about Budi") + NumberedParagraph("") + "<w:altChunk xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' r:id='x'/>",
            "<w:style w:type='paragraph' w:styleId='Head1'><w:name w:val='Head1'/><w:pPr><w:numPr><w:numId w:val='1'/></w:numPr><w:outlineLvl w:val='0'/></w:pPr></w:style>",
            $"<w:abstractNum w:abstractNumId='1'>{NumLevel(0, "upperLetter", "%1.")}</w:abstractNum><w:num w:numId='1'><w:abstractNumId w:val='1'/></w:num>");
        async Task<string> Build(string name, string body, params (string Id, string Target, byte[]? Content)[] chunks)
        {
            string file = Path.Combine(directory, name);
            Result(await tools.CreateWord(file, new([new("paragraph", "seed")])));
            using var z = ZipFile.Open(file, ZipArchiveMode.Update);
            ReadingFixtures.Put(z, "word/document.xml", $"<w:document {ns}><w:body>{body}<w:sectPr/></w:body></w:document>");
            ReadingFixtures.Put(z, "word/_rels/document.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
                + string.Concat(chunks.Select(c => $"<Relationship Id='{c.Id}' Type='{relation}' Target='{c.Target}'{(c.Target.StartsWith("http", StringComparison.Ordinal) ? " TargetMode='External'" : "")}/>")) + "</Relationships>");
            foreach (var (_, target, content) in chunks)
                if (content is not null)
                {
                    using var stream = z.CreateEntry("word/" + target).Open();
                    stream.Write(content);
                }
            return file;
        }
        static string Chunk(string id) => $"<w:altChunk r:id='{id}'/>";
        static byte[] Utf8(string text) => Encoding.UTF8.GetBytes(text);
        string path = await Build("imports.docx", NumberedParagraph("Before") + Chunk("html") + NumberedParagraph("After Budi") + Chunk("docx") + Chunk("rtf") + Chunk("mht") + Chunk("out") + Chunk("gone") + Chunk("bad") + Chunk("none"),
            ("html", "afchunk.htm", Utf8(html)), ("docx", "afchunk2.docx", File.ReadAllBytes(inner)), ("rtf", "afchunk3.rtf", Utf8("{\\rtf1 text}")), ("mht", "afchunk4.htm", Utf8("MIME-Version: 1.0\r\n\r\ntext")),
            ("out", "https://example.invalid/a.htm", null), ("gone", "missing.htm", null), ("bad", "afchunk5.docx", [0x50, 0x4b, 3, 4, 0, 0]));
        const string body = "word/document.xml#body/block/";
        var items = Items(tools.ReadWord(path)).EnumerateArray().ToArray();
        string?[] locators = items.Select(i => i.GetProperty("locator").GetString()![body.Length..]).ToArray();
        Check(items[1].GetRawText() == "{\"locator\":\"" + body + "2\",\"type\":\"importedContent\",\"part\":\"word/afchunk.htm\",\"format\":\"html\",\"blocks\":5}", "read announces imported HTML with its part and number of blocks: " + items[1].GetRawText());
        Check(locators.SequenceEqual(["1", "2", "2/chunk/1", "2/chunk/2", "2/chunk/3", "2/chunk/4", "2/chunk/5", "3", "4", "4/chunk/1", "4/chunk/2", "4/chunk/3", "4/chunk/4", "5", "6", "7", "8", "9", "10"]), "imported blocks have locators of their own and leave the numbers of the body blocks unchanged: " + string.Join(" ", locators));
        Check(items[2].GetProperty("headingLevel").GetInt32() == 1 && items[2].GetProperty("text").GetString() == "Assessment letter" && items[3].GetProperty("text").GetString() == "Dear Budi & team" && items[5].GetProperty("rows")[0][1].GetString() == "90",
            "imported HTML is read as headings, paragraphs and tables");
        Check(items[9].GetProperty("list").GetProperty("label").GetString() == "A." && items[9].GetProperty("type").GetString() == "heading" && items[12].GetProperty("type").GetString() == "unsupported", "an imported Word document is read with its own styles and numbering; content it imports itself is not followed");
        string[] reasons = items[13..].Select(i => i.GetProperty("type").GetString() + ":" + i.GetProperty("reason").GetString()).ToArray();
        string[] expected = ["RTF", "MHTML", "never fetched", "part is missing", "damaged", "relationship is missing"];
        Check(reasons.Length == expected.Length && reasons.Zip(expected).All(r => r.First.StartsWith("unsupported:", StringComparison.Ordinal) && r.First.Contains(r.Second, StringComparison.Ordinal)), "content that is not read says why: " + string.Join(" | ", reasons));
        Check(Items(tools.ReadWord(path, startBlock: 4, count: 1)).GetArrayLength() == 5 && Items(tools.ReadWord(path, startBlock: 4, count: 1, skipEmpty: true)).GetArrayLength() == 4, "startBlock and count take an import as one block; skipEmpty applies inside it");
        var runs = Items(tools.ReadWord(path, startBlock: 2, count: 1, includeRuns: true))[2].GetProperty("runs");
        Check(runs[1].GetProperty("text").GetString() == "Budi" && runs[1].GetProperty("bold").GetBoolean(), "includeRuns applies to imported content");
        var page = Result(tools.ReadWord(path, pageSize: 4)).GetProperty("result");
        var next = Items(tools.ReadWord(path, pageSize: 4, continuation: page.GetProperty("pagination").GetProperty("next").GetString()));
        Check(next[0].GetProperty("locator").GetString() == body + "2/chunk/3", "paging continues inside imported content");

        static string Revision(string file) => "sha256:" + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(file))).ToLowerInvariant();
        string revision = Revision(path), image = items[6].GetProperty("images")[0].GetProperty("relationshipId").GetString()!;
        var extracted = await tools.ReadWordImage(path, image, revision);
        Check(image.StartsWith("chunk2:", StringComparison.Ordinal) && extracted.IsError != true && extracted.Content.OfType<ModelContextProtocol.Protocol.ImageContentBlock>().Single().MimeType == "image/png", "read_word_image extracts an image of imported content: " + image);
        Error(await tools.ReadWordImage(path, "chunk3:rId2", revision), "unsupported_structure");

        var headings = Items(tools.ReadWordOutline(path));
        Check(headings[0].GetProperty("bodyBlocks").GetInt32() == 10 && headings[1].GetProperty("locator").GetString() == body + "2/chunk/1" && headings[1].GetProperty("block").GetInt32() == 2 && headings[2].GetProperty("label").GetString() == "A.", "inspect lists imported headings with the body block to read");
        var found = Items(tools.FindWordText(path, "Budi")).EnumerateArray().ToArray();
        Check(found[0].GetProperty("matchCount").GetInt32() == 3 && found[0].GetProperty("unsupportedBlocksNotSearched").GetInt32() == 7
            && found[1].GetProperty("locator").GetString() == body + "2/chunk/2" && found[1].GetProperty("editLocator").ValueKind == JsonValueKind.Null && found[2].GetProperty("editLocator").GetString() == body + "3", "search finds imported text, which has no editLocator");
        string output = Path.Combine(directory, "imports.md");
        var summary = Result(await tools.ExportWordMarkdown(path, output)).GetProperty("summary");
        string md = File.ReadAllText(output, Encoding.UTF8);
        Check(md.StartsWith("Before\n\n# Assessment letter\n\nDear **Budi** & team\n\n\\- First point\n\n| Score | 90 |\n|---|---|\n\n![Seal](chunk2:", StringComparison.Ordinal) && md.Contains("After Budi\n\n# A. Annex\n\nAnnex text about Budi\n\n<!-- unsupported block: altChunk -->", StringComparison.Ordinal)
            && summary.GetProperty("importedParts").GetInt32() == 2 && summary.GetProperty("unsupportedBlocks").GetInt32() == 7, "Markdown contains imported content in place: " + JsonSerializer.Serialize(md));
        var related = Items(tools.ReadWordParts(path, null)).GetRawText();
        Check(!related.Contains("afchunk.htm", StringComparison.Ordinal) && !related.Contains("afchunk2.docx", StringComparison.Ordinal) && related.Contains("afchunk3.rtf", StringComparison.Ordinal), "part=related lists only the imports read leaves out");
        string changed = await Build("imports-changed.docx", NumberedParagraph("Before") + Chunk("html"), ("html", "other.htm", Utf8(html.Replace("90", "95", StringComparison.Ordinal))));
        var differences = Items(tools.CompareWord(path, changed, 1, 1, 2));
        Check(differences.GetArrayLength() == 1 && differences[0].GetProperty("left").GetProperty("locator").GetString() == body + "2/chunk/4", "compare finds a change inside imported content, not the name of its part");
        Error(await tools.EditWord(path, Path.Combine(directory, "imports-edited.docx"), revision, [new(body + "2/chunk/2", new("paragraph", "x"))]), "unsupported_edit");
        Check(Revision(path) == revision, "reading imported content leaves the file unchanged");
    }
}
