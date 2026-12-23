using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;

namespace Folira;

// List and heading labels counted from numbering.xml, and the strikethrough and highlight that
// read and export_word_markdown show. Every expected label is the one Microsoft Word reported
// for the same paragraphs (Range.ListFormat.ListString), including those that look odd.
public static partial class ReadingVerification
{
    static string NumLevel(int level, string format, string text, string start = "1", string extra = "", string? style = null)
        => $"<w:lvl w:ilvl='{level}'>" + (start == "" ? "" : $"<w:start w:val='{start}'/>") + $"<w:numFmt w:val='{format}'/>"
            + (style is null ? "" : $"<w:pStyle w:val='{style}'/>") + extra + $"<w:lvlText w:val='{text}'/></w:lvl>";

    static string NumPr(string? numId, int? level)
        => "<w:numPr>" + (level is null ? "" : $"<w:ilvl w:val='{level}'/>") + (numId is null ? "" : $"<w:numId w:val='{numId}'/>") + "</w:numPr>";

    static string NumberedParagraph(string text, string? numId = null, int? level = null, string? style = null, string mark = "")
        => "<w:p><w:pPr>" + (style is null ? "" : $"<w:pStyle w:val='{style}'/>") + (numId is null && level is null ? "" : NumPr(numId, level))
            + (mark == "" ? "" : $"<w:rPr>{mark}</w:rPr>") + "</w:pPr>" + (text == "" ? "" : $"<w:r><w:t>{text}</w:t></w:r>") + "</w:p>";

    // A document whose body, styles and numbering are the given WordprocessingML.
    static async Task<string> NumberedDocument(Tools tools, string path, string body, string styles, string numbering)
    {
        Result(await tools.CreateWord(path, new([new("numbered", "seed")])));
        const string ns = "xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'";
        using var z = ZipFile.Open(path, ZipArchiveMode.Update);
        ReadingFixtures.Put(z, "word/document.xml", $"<w:document {ns}><w:body>{body}<w:sectPr/></w:body></w:document>");
        ReadingFixtures.Put(z, "word/styles.xml", $"<w:styles {ns}><w:style w:type='paragraph' w:default='1' w:styleId='Normal'><w:name w:val='Normal'/></w:style>{styles}</w:styles>");
        ReadingFixtures.Put(z, "word/numbering.xml", $"<w:numbering {ns}>{numbering}</w:numbering>");
        return path;
    }

    static string LabelOf(JsonElement block)
        => !block.TryGetProperty("list", out var list) ? "-" : list.TryGetProperty("label", out var label) ? label.GetString()! : "(" + list.GetProperty("format").GetString() + ")";

    static async Task WordNumberingAsync(string directory, Tools tools)
    {
        string outline = NumLevel(0, "decimal", "%1.") + NumLevel(1, "lowerLetter", "%2.") + NumLevel(2, "lowerRoman", "%3)");
        string legal = NumLevel(0, "decimal", "%1") + NumLevel(1, "decimal", "%1.%2") + NumLevel(2, "decimal", "%1.%2.%3") + NumLevel(3, "decimal", "%1.%2.%3.%4");
        static string Restart(int level, int start) => $"<w:lvlOverride w:ilvl='{level}'><w:startOverride w:val='{start}'/></w:lvlOverride>";
        static string P(string num, int level) => NumberedParagraph("item", num, level);
        static string Styled(string style, string? num = null, int? level = null) => NumberedParagraph("item", num, level, style);
        static string Style(string id, string? based, string? numPr) => $"<w:style w:type='paragraph' w:styleId='{id}'><w:name w:val='{id}'/>" + (based is null ? "" : $"<w:basedOn w:val='{based}'/>") + $"<w:pPr>{numPr}</w:pPr></w:style>";

        // Each case: its definition (abstractNum 1), further instances and definitions, the body and Word's labels.
        (string Name, string Definition, string Instances, string Body, string Labels)[] cases =
        [
            ("nested levels continue across ordinary paragraphs", outline, "",
                P("1", 0) + P("1", 1) + P("1", 1) + P("1", 2) + P("1", 2) + P("1", 1) + P("1", 0) + P("1", 1) + NumberedParagraph("plain") + P("1", 0), "1.|a.|b.|i)|ii)|c.|2.|a.|-|3."),
            ("a level skipped by a deeper item counts as used", legal, "", P("1", 1) + P("1", 1) + P("1", 0) + P("1", 1) + P("1", 3) + P("1", 2), "1.1|1.2|2|2.1|2.1.1.1|2.1.2"),
            ("instances of one definition continue each other", outline, "<w:num w:numId='2'><w:abstractNumId w:val='1'/></w:num>", P("1", 0) + P("2", 0) + P("1", 0), "1.|2.|3."),
            ("a start override restarts once", outline, "<w:num w:numId='2'><w:abstractNumId w:val='1'/>" + Restart(0, 1) + "</w:num>",
                P("1", 0) + P("1", 0) + P("2", 0) + P("2", 0) + P("1", 0) + P("2", 0), "1.|2.|1.|2.|3.|4."),
            ("a start override restarts only the level its instance is first used at", legal, "<w:num w:numId='2'><w:abstractNumId w:val='1'/>" + Restart(0, 1) + Restart(1, 1) + "</w:num>",
                P("1", 0) + P("1", 0) + P("1", 1) + P("1", 1) + P("2", 1) + P("2", 0) + P("2", 1), "1|2|2.1|2.2|2.1|3|3.1"),
            ("an override at a level used later does not restart it", legal, "<w:num w:numId='2'><w:abstractNumId w:val='1'/>" + Restart(0, 1) + Restart(1, 1) + "</w:num>",
                P("1", 0) + P("2", 0) + P("2", 0) + P("1", 1) + P("1", 1) + P("2", 1) + P("1", 1), "1|1|2|2.1|2.2|2.3|2.4"),
            ("an overridden start is kept when the level restarts", legal, "<w:num w:numId='2'><w:abstractNumId w:val='1'/>" + Restart(1, 5) + "</w:num>",
                P("1", 0) + P("1", 1) + P("2", 1) + P("2", 0) + P("2", 1) + P("1", 1), "1|1.1|1.5|2|2.5|2.6"),
            ("a replaced level definition continues the count", outline, "<w:num w:numId='2'><w:abstractNumId w:val='1'/><w:lvlOverride w:ilvl='0'>" + NumLevel(0, "upperLetter", "(%1)", "10") + "</w:lvlOverride></w:num>",
                P("1", 0) + P("1", 0) + P("2", 0) + P("2", 0) + P("1", 0), "1.|2.|(C)|(D)|5."),
            ("lvlRestart 0 never restarts and 1 restarts after level 1 only",
                NumLevel(0, "decimal", "%1.") + NumLevel(1, "decimal", "%1.%2", "1", "<w:lvlRestart w:val='0'/>") + NumLevel(2, "decimal", "%1.%2.%3", "1", "<w:lvlRestart w:val='1'/>"), "",
                P("1", 0) + P("1", 1) + P("1", 2) + P("1", 2) + P("1", 1) + P("1", 2) + P("1", 0) + P("1", 1) + P("1", 2), "1.|1.1|1.1.1|1.1.2|1.2|1.2.3|2.|2.3|2.3.1"),
            ("legal numbering shows decimal digits", NumLevel(0, "upperRoman", "%1.") + NumLevel(1, "decimal", "%1.%2", "1", "<w:isLgl/>") + NumLevel(2, "lowerLetter", "%1-%3"), "",
                P("1", 0) + P("1", 0) + P("1", 1) + P("1", 2), "I.|II.|2.1|II-a"),
            ("a missing start is 0", NumLevel(0, "decimal", "%1.", ""), "", P("1", 0) + P("1", 0), "0.|1."),
            ("letters repeat after z", NumLevel(0, "lowerLetter", "%1)", "25"), "", P("1", 0) + P("1", 0) + P("1", 0) + P("1", 0), "y)|z)|aa)|bb)"),
            ("other formats, a fixed text, a deeper level in the text and no text",
                NumLevel(0, "none", "Step") + NumLevel(1, "decimalZero", "%2") + NumLevel(2, "ordinal", "%3") + NumLevel(3, "decimal", "x%4 %5") + NumLevel(4, "decimal", ""), "",
                P("1", 0) + P("1", 1) + P("1", 2) + P("1", 3) + P("1", 4), "Step|01|1st|(decimal)|(decimal)"),
            ("a bullet has no label and adds nothing to a deeper one", NumLevel(0, "decimal", "%1.") + NumLevel(1, "bullet", "\uF0B7") + NumLevel(2, "decimal", "%1.%2.%3"), "",
                P("1", 0) + P("1", 1) + P("1", 2), "1.|(bullet)|1..1"),
            ("an undefined level shows no label", NumLevel(0, "decimal", "%1."), "", P("1", 0) + P("1", 2) + P("1", 0), "1.|(none)|2."),
            ("empty paragraphs count; removed or hidden paragraph marks and unknown lists do not", outline, "",
                P("1", 0) + NumberedParagraph("", "1", 0) + P("1", 0) + NumberedParagraph("item", "1", 0, mark: "<w:del w:id='90' w:author='x'/>") + P("1", 0)
                + NumberedParagraph("item", "1", 0, mark: "<w:moveFrom w:id='91' w:author='x'/>") + NumberedParagraph("item", "1", 0, mark: "<w:vanish/>")
                + NumberedParagraph("item", "1", 0, mark: "<w:ins w:id='92' w:author='x'/>") + P("77", 0) + P("0", 0) + P("1", 0), "1.|2.|3.|-|4.|-|-|5.|-|-|6."),
            ("heading styles number through their linked levels", NumLevel(0, "decimal", "%1", style: "H1") + NumLevel(1, "decimal", "%1.%2", style: "H2") + NumLevel(2, "decimal", "%1.%2.%3", style: "H3"), "",
                Styled("H1") + Styled("H2") + Styled("H2Derived") + Styled("H2", null, 2) + Styled("H2", "0") + Styled("H1") + Styled("H2", "1") + Styled("H2") + Styled("Wrong"), "1|1.1|1.2|1.2.1|-|2|3|3.1|-"),
            ("a numbering style link uses the linked levels with its own count", outline, "<w:num w:numId='2'><w:abstractNumId w:val='2'/></w:num>", P("2", 0) + P("2", 1) + P("1", 0), "1.|a.|1."),
        ];
        string styles = Style("H1", null, NumPr("1", null)) + Style("H2", "H1", NumPr(null, 1)) + Style("H3", "H1", NumPr(null, 2)) + Style("H2Derived", "H2", null) + Style("Wrong", null, NumPr("1", 1))
            + "<w:style w:type='numbering' w:styleId='Linked'><w:name w:val='Linked'/><w:pPr><w:numPr><w:numId w:val='1'/></w:numPr></w:pPr></w:style>";
        for (int i = 0; i < cases.Length; i++)
        {
            var (name, definition, instances, body, labels) = cases[i];
            string file = await NumberedDocument(tools, Path.Combine(directory, $"numbering-{i + 1}.docx"), body, styles,
                $"<w:abstractNum w:abstractNumId='1'>{definition}</w:abstractNum><w:abstractNum w:abstractNumId='2'><w:numStyleLink w:val='Linked'/></w:abstractNum><w:num w:numId='1'><w:abstractNumId w:val='1'/></w:num>{instances}");
            string actual = string.Join("|", Items(tools.ReadWord(file)).EnumerateArray().Select(LabelOf));
            Check(actual == labels, "labels as Word shows them: " + name + (actual == labels ? "" : $" (expected {labels}, actual {actual})"));
        }

        // Every view of one document: read (table cells, later pages), the outline, Markdown and compare.
        static string Cell(string blocks) => $"<w:tc><w:tcPr/>{blocks}</w:tc>";
        string views = Style("Head1", null, NumPr("2", 0) + "<w:outlineLvl w:val='0'/>") + Style("Head2", null, NumPr("2", 1) + "<w:outlineLvl w:val='1'/>");
        string viewNumbering = $"<w:abstractNum w:abstractNumId='1'>{outline}</w:abstractNum><w:abstractNum w:abstractNumId='2'>{legal}</w:abstractNum><w:abstractNum w:abstractNumId='3'>{NumLevel(0, "bullet", "\uF0B7")}</w:abstractNum>"
            + "<w:num w:numId='1'><w:abstractNumId w:val='1'/></w:num><w:num w:numId='2'><w:abstractNumId w:val='2'/></w:num><w:num w:numId='3'><w:abstractNumId w:val='3'/></w:num>";
        string first = NumberedParagraph("Open the menu", "1", 0);
        string rest = NumberedParagraph("Scope", style: "Head1") + NumberedParagraph("Detail", style: "Head2") + NumberedParagraph("An ordinary paragraph")
            + NumberedParagraph("Choose a row", "1", 0) + "<w:p><w:pPr>" + NumPr("1", 1) + "</w:pPr><w:r><w:t>With a filter</w:t><w:br/><w:t>second line</w:t></w:r></w:p>" + NumberedParagraph("Point", "3", 0)
            + "<w:tbl><w:tr>" + Cell(NumberedParagraph("In a cell", "1", 0)) + Cell(NumberedParagraph("In a cell", "1", 1)) + Cell(NumberedParagraph("Plain")) + "</w:tr></w:tbl>"
            + NumberedParagraph("Return to step 2", "1", 0);
        string path = await NumberedDocument(tools, Path.Combine(directory, "numbering-views.docx"), first + rest, views, viewNumbering);
        var items = Items(tools.ReadWord(path));
        Check(items[0].GetProperty("list").GetRawText() == "{\"label\":\"1.\",\"level\":1,\"format\":\"decimal\"}" && items[5].GetProperty("list").GetRawText() == "{\"label\":\"a.\",\"level\":2,\"format\":\"lowerLetter\"}"
            && items[6].GetProperty("list").GetRawText() == "{\"level\":1,\"format\":\"bullet\"}" && !items[3].TryGetProperty("list", out _), "read reports list label, 1-based level and format, only on numbered paragraphs");
        var row = items[7].GetProperty("rows")[0];
        Check(LabelOf(row[0].GetProperty("blocks")[0]) == "3." && LabelOf(row[1].GetProperty("blocks")[0]) == "a." && row[2].GetString() == "Plain" && LabelOf(items[8]) == "4.", "list items in table cells are counted and carry their label; plain cells stay text");
        Check(LabelOf(Items(tools.ReadWord(path, startBlock: 9, count: 1))[0]) == "4." && LabelOf(Items(tools.ReadWord(path, format: "detailed"))[4]) == "2.", "labels do not depend on the blocks read or on the format");
        var headings = Items(tools.ReadWordOutline(path));
        Check(headings[1].GetProperty("label").GetString() == "1" && headings[2].GetProperty("label").GetString() == "1.1" && headings[2].GetProperty("text").GetString() == "Detail", "inspect lists headings with their number");
        string output = Path.Combine(directory, "numbering-views.md");
        var data = Result(await tools.ExportWordMarkdown(path, output));
        string md = File.ReadAllText(output, Encoding.UTF8), expected = "1. Open the menu\n\n# 1 Scope\n\n## 1.1 Detail\n\nAn ordinary paragraph\n\n2. Choose a row\n  - a. With a filter\n    second line\n- Point\n\n"
            + "| 3. In a cell | a. In a cell | Plain |\n|---|---|---|\n\n4. Return to step 2\n";
        Check(md == expected && data.GetProperty("summary").GetProperty("listItems").GetInt32() == 7, "Markdown writes the numbers Word shows, a label that is no Markdown marker after a bullet" + (md == expected ? "" : " (actual " + JsonSerializer.Serialize(md) + ")"));
        string inserted = await NumberedDocument(tools, Path.Combine(directory, "numbering-inserted.docx"), rest + first, views, viewNumbering);
        var differences = Items(tools.CompareWord(path, inserted, 2, 1, 7));
        Check(differences.GetArrayLength() == 0, "compare ignores numbers, so an added item does not change every later one");
    }

    static async Task WordMarksAsync(string directory, Tools tools)
    {
        string path = Path.Combine(directory, "marks.docx");
        Result(await tools.CreateWord(path, new([new("heading", "Old "), new("paragraph", "seed")])));
        var W = ReadingPackage.W;
        XElement Mark(string name, string? value = null) => new(W + name, value is null ? null : new XAttribute(W + "val", value));
        XElement Run(string text, params XElement[] marks) => new(W + "r", new XElement(W + "rPr", marks), new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
        EditBody(path, body =>
        {
            var blocks = body.Elements(W + "p").ToArray();
            blocks[0].Add(Run("scope", Mark("strike")));
            blocks[1].Elements(W + "r").Remove();
            blocks[1].Add(Run("Menu "), Run("User", Mark("strike")), Run(" and "), Run("gone ", Mark("dstrike")), Run("kept", Mark("strike", "0")), Run(" "),
                Run("Phase", Mark("highlight", "cyan")), Run(" 1", Mark("highlight", "cyan"), Mark("color", "FF0000")), Run("Later", Mark("highlight", "yellow"), Mark("b"), Mark("strike")), Run(" none", Mark("highlight", "none")),
                Run(" a ~~b~~ 1~2"), Run("  ", Mark("highlight", "green")));
        });
        string output = Path.Combine(directory, "marks.md");
        var summary = Result(await tools.ExportWordMarkdown(path, output)).GetProperty("summary");
        string md = File.ReadAllText(output, Encoding.UTF8);
        string expected = "# Old ~~scope~~\n\nMenu ~~User~~ and ~~gone~~ kept <mark class=\"cyan\">Phase 1</mark><mark class=\"yellow\">~~**Later**~~</mark> none a \\~\\~b\\~\\~ 1~2\n";
        Check(md == expected, "strikethrough becomes ~~ and highlight a mark with its colour, also in headings; literal ~~ is escaped" + (md == expected ? "" : " (actual " + JsonSerializer.Serialize(md) + ")"));
        Check(summary.GetProperty("strikeRuns").GetInt32() == 4 && summary.GetProperty("highlightRuns").GetRawText() == "{\"cyan\":1,\"yellow\":1}", "the summary counts struck pieces and highlighted pieces per colour");
        var runs = Items(tools.ReadWord(path, includeRuns: true))[1].GetProperty("runs").EnumerateArray().ToArray();
        JsonElement Piece(string text) => runs.Single(r => r.GetProperty("text").GetString() == text);
        Check(Piece("User").GetProperty("strike").GetBoolean() && Piece("gone ").GetProperty("strike").GetBoolean() && !Piece("kept").TryGetProperty("strike", out _)
            && Piece("Phase").GetProperty("highlight").GetString() == "cyan" && Piece("Later").GetProperty("highlight").GetString() == "yellow" && !Piece(" none").TryGetProperty("highlight", out _), "read runs report strike and the highlight colour");
        Check(Piece("Later").GetProperty("otherFormatting").EnumerateArray().Select(v => v.GetString()).SequenceEqual(["highlight", "strike"]), "both stay in otherFormatting, because edit_word cannot write them");
    }
}
