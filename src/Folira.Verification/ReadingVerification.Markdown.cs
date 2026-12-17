using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;

namespace Folira;

public static partial class ReadingVerification
{
    // export_word_markdown: block mapping, inline syntax, escaping, tables, images, revisions,
    // content controls and fields, plus publication rules.
    static async Task MarkdownAsync(string directory, Tools tools)
    {
        string path = Path.Combine(directory, "markdown.docx");
        Result(await tools.CreateWord(path, new([new("heading", "Title"), new("paragraph", "Intro"), new("bullet", "Bullet one"), new("bullet", "Bullet two"), new("numbered", "Step one"), new("paragraph", "Tail")])));
        var W = ReadingPackage.W; XNamespace R = ReadingPackage.R, A = ReadingPackage.A;
        XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XElement Run(string text, bool bold = false, bool italic = false) => new(W + "r",
            bold || italic ? new XElement(W + "rPr", bold ? new XElement(W + "b") : null, italic ? new XElement(W + "i") : null) : null,
            new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
        XElement P(params object[] content) => new(W + "p", content);
        XElement Cell(object? tcPr, params object[] blocks) => new(W + "tc", tcPr, blocks);
        XElement Span(int n) => new(W + "tcPr", new XElement(W + "gridSpan", new XAttribute(W + "val", n)));
        XElement Merge(string? value) => new(W + "tcPr", new XElement(W + "vMerge", value is null ? null : new XAttribute(W + "val", value)));
        using (var z = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            XDocument xml;
            using (var stream = z.GetEntry("word/document.xml")!.Open()) xml = XDocument.Load(stream);
            var tail = xml.Descendants(W + "p").Single(p => p.Value == "Tail");
            tail.AddBeforeSelf(
                P(Run("Bold", bold: true), Run(" and "), Run("italic", italic: true), Run(" and "), Run("both", true, true), Run(" end")),
                P(Run("See "), new XElement(W + "hyperlink", new XAttribute(R + "id", "rIdLink"), Run("the site")), Run(" or "), new XElement(W + "hyperlink", new XAttribute(W + "anchor", "_Toc1"), Run("section"))),
                P(Run("a*b [x] <tag> user_id _lead back\\slash `code`")),
                P(Run("# not heading")),
                P(Run("1. not list")),
                P(Run("line one"), new XElement(W + "r", new XElement(W + "br")), Run("- line two")),
                new XElement(W + "p"),
                P(Run("   ")),
                P(Run("kept "), new XElement(W + "ins", Run("inserted")), new XElement(W + "del", new XElement(W + "r", new XElement(W + "delText", "deleted"))), Run(" text")),
                P(Run("Field "), new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin"))), new XElement(W + "r", new XElement(W + "instrText", " PAGE ")),
                    new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "separate"))), Run("7"), new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")))),
                new XElement(W + "sdt", new XElement(W + "sdtPr"), new XElement(W + "sdtContent", P(Run("Inside control")))),
                P(new XElement(W + "r", new XElement(W + "drawing", new XElement(Wp + "inline", new XElement(Wp + "docPr", new XAttribute("id", 9), new XAttribute("name", "Picture"), new XAttribute("descr", "Alt [text]")),
                    new XElement(A + "graphic", new XElement(A + "graphicData", new XElement(A + "blip", new XAttribute(R + "embed", "rIdImg")))))))),
                new XElement(W + "tbl",
                    new XElement(W + "tr", Cell(null, P(Run("H1"))), Cell(null, P(Run("H2"))), Cell(null, P(Run("H3")))),
                    new XElement(W + "tr", Cell(Span(2), P(Run("wide"))), Cell(Merge("restart"), P(Run("tall")))),
                    new XElement(W + "tr", Cell(null, P(Run("a|b")), P(Run("second"))), Cell(null, new XElement(W + "tbl", new XElement(W + "tr", Cell(null, P(Run("x"))), Cell(null, P(Run("y")))))), Cell(Merge(null), P()))),
                new XElement(W + "customXml", P(Run("Custom wrapped"))));
            ReadingFixtures.Put(z, "word/document.xml", xml.ToString(SaveOptions.DisableFormatting));
            XDocument rels;
            using (var stream = z.GetEntry("word/_rels/document.xml.rels")!.Open()) rels = XDocument.Load(stream);
            rels.Root!.Add(new XElement(ReadingPackage.P + "Relationship", new XAttribute("Id", "rIdLink"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"), new XAttribute("Target", "https://example.com/a b"), new XAttribute("TargetMode", "External")));
            ReadingFixtures.Put(z, "word/_rels/document.xml.rels", rels.ToString(SaveOptions.DisableFormatting));
        }
        byte[] before = SHA256.HashData(File.ReadAllBytes(path));
        string revision = "sha256:" + Convert.ToHexString(before).ToLowerInvariant();
        string output = Path.Combine(directory, "markdown.md");
        var data = Result(tools.ExportWordMarkdown(path, output, revision).Result);
        string md = File.ReadAllText(output, Encoding.UTF8);
        byte[] bytes = File.ReadAllBytes(output);
        Check(data.GetProperty("output").GetProperty("revision").GetString() == "sha256:" + Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant()
            && data.GetProperty("output").GetProperty("bytes").GetInt32() == bytes.Length && !(bytes is [0xEF, 0xBB, 0xBF, ..]), "markdown export reports the written file's hash and size, UTF-8 without BOM");
        Check(md.Contains("# Title\n") && md.Contains("Intro\n\n"), "headings use # by outline level and paragraphs are separated by blank lines");
        Check(md.Contains("- Bullet one\n- Bullet two\n") && md.Contains("1. Step one\n"), "bullet and numbered paragraphs become one consecutive list");
        Check(md.Contains("**Bold** and *italic* and ***both*** end"), "direct bold/italic become emphasis");
        Check(md.Contains("See [the site](https://example.com/a%20b) or section"), "external hyperlinks become links; internal anchors stay text");
        Check(md.Contains("a\\*b \\[x\\] \\<tag> user_id \\_lead back\\\\slash \\`code\\`"), "Markdown syntax characters are escaped; underscores inside words are not");
        Check(md.Contains("\\# not heading") && md.Contains("1\\. not list") && md.Contains("line one\n\\- line two"), "text that would start a heading, list or item is escaped at line starts, including after line breaks");
        Check(md.Contains("kept inserted text") && !md.Contains("deleted"), "inserted revision text is kept and deleted text omitted");
        Check(md.Contains("Field 7") && !md.Contains("PAGE"), "field results are kept and instructions dropped");
        Check(md.Contains("Inside control") && md.Contains("Custom wrapped"), "content controls and custom XML wrappers are unwrapped");
        Check(md.Contains("![Alt \\[text\\]](rIdImg)"), "images are referenced by relationship ID with their escaped alt text");
        Check(md.Contains("| H1 | H2 | H3 |\n|---|---|---|\n| wide |  | tall |\n| a\\|b<br>second | x ; y |  |\n"), "tables are pipe tables: spans and vertical merges leave empty cells, pipes escaped, paragraphs joined with <br>, nested tables flattened");
        var summary = data.GetProperty("summary");
        Check(summary.GetProperty("headings").GetInt32() == 1 && summary.GetProperty("listItems").GetInt32() == 3 && summary.GetProperty("tables").GetInt32() == 1 && summary.GetProperty("tableRows").GetInt32() == 4
            && summary.GetProperty("mergedCells").GetInt32() == 2 && summary.GetProperty("nestedTables").GetInt32() == 1 && summary.GetProperty("images").GetInt32() == 1
            && summary.GetProperty("emptyParagraphsSkipped").GetInt32() == 2 && summary.GetProperty("trackedChanges").GetInt32() == 2, "summary counts headings, list items, tables, merges, images, skipped paragraphs and tracked changes");
        Error(tools.ExportWordMarkdown(path, output, revision).Result, "output_exists");
        Check(md == File.ReadAllText(output, Encoding.UTF8), "an existing output is never replaced");
        Error(tools.ExportWordMarkdown(path, Path.Combine(directory, "markdown.txt")).Result, "invalid_input");
        Error(tools.ExportWordMarkdown(path, Path.Combine(directory, "stale.md"), "sha256:" + new string('0', 64)).Result, "stale_revision");
        Check(!File.Exists(Path.Combine(directory, "stale.md")) && !Directory.EnumerateDirectories(directory, ".folira-*").Any(), "refused exports leave no output or staging directory");
        Error(tools.ExportWordMarkdown(Path.Combine(directory, "absent.xlsx"), Path.Combine(directory, "workbook.md")).Result, "invalid_input");
        Check(before.SequenceEqual(SHA256.HashData(File.ReadAllBytes(path))), "markdown export leaves the source unchanged");
    }
}
