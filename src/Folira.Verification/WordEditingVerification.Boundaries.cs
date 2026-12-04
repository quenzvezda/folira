using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using static Folira.WordSyntheticFixtures;

namespace Folira;

// Review findings: localized style ids, page and column breaks, objects between matched
// characters, emptied runs, adjacent tables and placeholders in content controls.
public static partial class WordEditingVerification
{
    static string OneCellTable(string id, string text)
        => "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>"
            + P(id, R(text)) + "</w:tc></w:tr></w:tbl>";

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

    // Page and column breaks are not line breaks: they read, replace and round-trip as themselves.
    static async Task Breaks(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "breaks.docx");
        Create(path, blocks:
        [
            P("80000001", R("Before") + "<w:r><w:br w:type=\"page\"/></w:r>" + R("After")),
            P("80000002", "<w:r><w:t>Left</w:t><w:br w:type=\"column\"/><w:t>Right</w:t><w:br w:type=\"textWrapping\"/><w:t>Line</w:t><w:br/><w:t>Two</w:t></w:r>"),
        ]);
        string revision = Revision(path);
        var texts = Texts(tools, path);
        Check(texts[0] == "Before\fAfter" && texts[1] == "Left\u000ERight\nLine\nTwo", "read_word reports page breaks as \\f, column breaks as U+000E and line breaks as \\n");
        var runs = Items(tools.ReadWord(path, includeRuns: true))[0].GetProperty("runs");
        Check(runs.EnumerateArray().Single().GetProperty("text").GetString() == "Before\fAfter", "includeRuns keeps the page break distinct from a line break");

        string kept = Fresh(directory, "breaks-page");
        Data(await tools.ReplaceWordText(path, kept, revision, "Before", "Start"));
        Check(Texts(tools, kept)[0] == "Start\fAfter" && BodyBlock(kept, 1).Descendants(W + "br").Single().Attribute(W + "type")?.Value == "page", "replacing text beside a page break keeps the page break");
        string lines = Fresh(directory, "breaks-lines");
        Data(await tools.ReplaceWordText(path, lines, revision, "Line\nTwo", "One line"));
        Check(Texts(tools, lines)[1] == "Left\u000ERight\nOne line" && BodyBlock(lines, 2).Descendants(W + "br").Count(b => b.Attribute(W + "type")?.Value == "column") == 1, "a line break can be replaced; the column break stays");

        string roundTrip = Fresh(directory, "breaks-round-trip");
        var readRuns = JsonSerializer.Deserialize<WordRun[]>(runs.GetRawText())!;
        Data(await tools.EditWord(path, roundTrip, revision,
        [
            new(L(1), new("paragraph", runs: readRuns)),
            new(L(2), new("paragraph", "Left\u000ERight\nLine")),
        ]));
        var breaks = BodyBlock(roundTrip, 1).Descendants(W + "br").Concat(BodyBlock(roundTrip, 2).Descendants(W + "br")).Select(b => b.Attribute(W + "type")?.Value ?? "line").ToArray();
        Check(Texts(tools, roundTrip)[0] == "Before\fAfter" && breaks.SequenceEqual(["page", "column", "line"]), "read_word runs passed back to edit_word write page and column breaks, not line breaks");
    }

    // Objects in the text flow stop a match even when they hold no extracted text; emptied runs go.
    static async Task InlineBoundaries(Tools tools, string directory)
    {
        const string Shape = "<w:r><mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><wp:inline><wp:extent cx=\"9525\" cy=\"9525\"/><wp:docPr id=\"20\" name=\"Shape 20\"/>"
            + "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/><wps:spPr/><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>"
            + "<mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>";
        string path = Path.Combine(directory, "inline-boundaries.docx");
        Create(path, blocks:
        [
            P("80000003", R("Shape") + Shape + R("Between")),
            P("80000004", R("Eq") + "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>" + R("Join")),
            P("80000005", R("Fld") + "<w:fldSimple w:instr=\" NUMPAGES \"/>" + R("Gap")),
            P("80000006", R("Keep ") + R("Drop", Bold) + R(" end")),
        ]);
        string revision = Revision(path);
        var report = Data(await tools.ReplaceWordText(path, Fresh(directory, "inline-objects"), revision, "e", "E")).GetProperty("replacement");
        Check(report.GetProperty("skippedCount").GetInt32() == 0, "single characters beside shapes, equations and simple fields are still replaceable");
        foreach (var (find, fragment, label) in new[]
        {
            ("ShapeBetween", "drawing or object", "a shape in mc:AlternateContent"),
            ("EqJoin", "equation", "an equation"),
            ("FldGap", "field boundary", "an empty simple field"),
        })
            Error(await tools.ReplaceWordText(path, Fresh(directory, "r"), revision, find, "x"), "no_replaceable_match", "replace_word_text across " + label, fragment);

        string empty = Fresh(directory, "inline-empty-run");
        Data(await tools.ReplaceWordText(path, empty, revision, "Drop", ""));
        var emptied = BodyBlock(empty, 4);
        Check(Texts(tools, empty)[3] == "Keep  end" && emptied.Elements(W + "r").Count() == 2 && emptied.Elements(W + "r").All(r => r.Elements(W + "t").Any()), "a run emptied by replacing with \"\" is removed");
    }

    // Word joins tables that touch, so edits that would leave two tables adjacent are refused.
    static async Task AdjacentTables(Tools tools, string directory)
    {
        string tables = Path.Combine(directory, "adjacent-tables.docx");
        Create(tables, blocks: [OneCellTable("81000001", "First"), P("81000002", R("Gap")), OneCellTable("81000003", "Second"), P("81000004", R("Tail"))]);
        string tablesRevision = Revision(tables);
        var table = new WordBlock("table", rows: [["New"]]);
        foreach (var (label, edit) in new (string, WordEdit)[]
        {
            ("deleting the paragraph between two tables", new(L(2), action: "delete")),
            ("replacing the paragraph between two tables with a table", new(L(2), table)),
            ("inserting a table directly after a table", new(L(1), action: "insertAfter", blocks: [table])),
            ("inserting a table directly before a table", new(L(3), action: "insertBefore", blocks: [table])),
        })
        {
            string output = Fresh(directory, "adjacent");
            Error(await tools.EditWord(tables, output, tablesRevision, [edit]), "unsupported_edit", label, "adjacent tables");
            Check(!File.Exists(output), label + " publishes no output");
        }
        string separated = Fresh(directory, "adjacent-separated");
        Data(await tools.EditWord(tables, separated, tablesRevision, [new(L(1), action: "insertAfter", blocks: [new("paragraph", "Separator"), table])]));
        Check(Texts(tools, separated).SequenceEqual(["<table>", "Separator", "<table>", "Gap", "<table>", "Tail"]), "a table inserted after a separating paragraph stays a separate table");
        Error(await tools.CreateWord(Fresh(directory, "adjacent-create"), new([table, table])), "unsupported_edit", "create_word with two consecutive tables", "adjacent tables");
    }

    static async Task ControlPlaceholders(Tools tools, string directory)
    {
        static string Control(string id, string text) => "<w:sdt><w:sdtPr><w:id w:val=\"" + id + "\"/></w:sdtPr><w:sdtContent>" + P("8200000" + id, R(text)) + "</w:sdtContent></w:sdt>";
        string path = Path.Combine(directory, "fill-controls.docx");
        Create(path, blocks:
        [
            P("82000001", R("Dear {{name}},")),
            Control("2", "Signed {{name}}"),
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>"
                + Control("3", "City: {{city}}") + P("82000004", R("")) + "</w:tc></w:tr></w:tbl>",
        ]);
        string revision = Revision(path);
        var values = new Dictionary<string, string> { ["name"] = "Ada", ["city"] = "Example Town" };
        var refusal = Error(await tools.FillWordTemplate(path, Fresh(directory, "fill-controls-refused"), revision, values), "unresolved_placeholders", "placeholders inside block-level content controls", "content control");
        Check(refusal.GetProperty("message").GetString()!.Contains("{{city}}"), "the placeholder in a content control inside a table cell is named");
        string output = Fresh(directory, "fill-controls");
        var report = Data(await tools.FillWordTemplate(path, output, revision, values, allowUnresolved: true)).GetProperty("fill");
        var skipped = report.GetProperty("skipped").EnumerateArray().ToArray();
        Check(report.GetProperty("found").GetInt32() == 3 && report.GetProperty("replacedCount").GetInt32() == 1 && skipped.Length == 2
            && skipped.All(s => s.GetProperty("reason").GetString() == "inside a content control") && skipped[0].GetProperty("locator").GetString() == L(2)
            && skipped[1].GetProperty("locator").GetString() == L(3) + "/row/1/cell/1/block/1", "fill reports placeholders in block-level content controls as skipped with their locators");
        Check(Texts(tools, output)[0] == "Dear Ada," && Part(output, "word/document.xml").Root!.Value.Contains("{{city}}"), "content-control placeholders stay unchanged");
    }
}
