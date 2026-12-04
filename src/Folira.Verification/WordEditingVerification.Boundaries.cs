using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using static Folira.WordSyntheticFixtures;

namespace Folira;

// Review findings: localized style ids, page and column breaks, objects between matched
// characters, emptied runs, adjacent tables and placeholders in content controls.
public static partial class WordEditingVerification
{
    static void Rewrite(string path, string part, Func<string, string> change)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        var entry = zip.GetEntry(part)!;
        string text;
        using (var reader = new StreamReader(entry.Open()))
            text = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(part).Open());
        writer.Write(change(text));
    }

    // A document saved by a German Word: built-in styles keep their English names but use localized ids.
    static async Task LocalizedStyles(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "localized-styles.docx");
        static string Localize(string xml) => xml.Replace("\"Normal\"/>", "\"Standard\"/>").Replace("w:styleId=\"Normal\"", "w:styleId=\"Standard\"")
            .Replace("\"Heading1\"", "\"berschrift1\"").Replace("\"Heading2\"", "\"berschrift2\"").Replace("\"Title\"/>", "\"Titel\"/>").Replace("w:styleId=\"Title\"", "w:styleId=\"Titel\"");
        Create(path, blocks: BodyBlocks.Select(Localize));
        Rewrite(path, "word/styles.xml", xml => Localize(xml).Replace("<w:name w:val=\"Standard\"/>", "<w:name w:val=\"Normal\"/>").Replace("<w:name w:val=\"Titel\"/>", "<w:name w:val=\"Title\"/>"));
        var source = Part(path, "word/styles.xml").Root!.Elements(W + "style").ToArray();
        Check(source.Any(s => (string?)s.Attribute(W + "styleId") == "Standard" && (string?)s.Element(W + "name")!.Attribute(W + "val") == "Normal")
            && source.Any(s => (string?)s.Attribute(W + "styleId") == "berschrift1" && (string?)s.Element(W + "name")!.Attribute(W + "val") == "heading 1"), "localized-style fixture uses the ids a German Word writes");
        string output = Fresh(directory, "localized-styles");
        Data(await tools.EditWord(path, output, Revision(path),
            [new(L(Beta), action: "insertAfter", blocks: [new("title", "New title"), new("heading", "New heading"), new("heading", "Deeper heading", level: 3)])]));
        var styles = Part(output, "word/styles.xml").Root!.Elements(W + "style").ToArray();
        string?[] Ids(string name) => styles.Where(s => string.Equals((string?)s.Element(W + "name")?.Attribute(W + "val"), name, StringComparison.OrdinalIgnoreCase)).Select(s => (string?)s.Attribute(W + "styleId")).ToArray();
        Check(styles.Count(s => (string?)s.Attribute(W + "type") == "paragraph" && (string?)s.Attribute(W + "default") == "1") == 1 && Ids("Normal").SequenceEqual(["Standard"]),
            "adding headings to a localized document keeps one default paragraph style");
        Check(Ids("heading 1").SequenceEqual(["berschrift1"]) && Ids("Title").SequenceEqual(["Titel"]) && !styles.Any(s => (string?)s.Attribute(W + "styleId") is "Heading1" or "Title" or "Normal"),
            "existing localized title and heading styles are reused by name, not duplicated");
        var added = styles.Single(s => (string?)s.Attribute(W + "styleId") == "Heading3");
        Check(added.Attribute(W + "default") is null && (string?)added.Element(W + "basedOn")!.Attribute(W + "val") == "Standard" && (string?)added.Element(W + "next")!.Attribute(W + "val") == "Standard",
            "a missing heading style is added without w:default and based on the document's Normal style");
        var body = Part(output, "word/document.xml").Root!.Element(W + "body")!.Elements().ToArray();
        string? Style(int block) => (string?)body[block - 1].Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val");
        Check(Style(Beta + 1) == "Titel" && Style(Beta + 2) == "berschrift1" && Style(Beta + 3) == "Heading3", "new title and heading paragraphs use the document's style ids");
        var items = Items(tools.ReadWord(output, count: 1000));
        Check(items[Beta + 1].GetProperty("headingLevel").GetInt32() == 1 && items[Beta + 2].GetProperty("headingLevel").GetInt32() == 3, "inserted headings read back at their levels");
        Preserved(path, output, [], "localized styles: insertions keep every original block", "word/styles.xml", "[Content_Types].xml");
    }
}
