using System.Text.Json;
using System.Xml.Linq;
using static Folira.WordSyntheticFixtures;

namespace Folira;

// Goals 2 and 3: replace_word_text and fill_word_template.
public static partial class WordEditingVerification
{
    const string Bold = "<w:b/>", BoldItalic = "<w:b/><w:i/>";
    const string Drawing = "<w:r><w:drawing><wp:inline><wp:extent cx=\"609600\" cy=\"304800\"/><wp:docPr id=\"9\" name=\"Picture 9\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"9\" name=\"\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rId10\"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

    static string Field(string instruction, string result)
        => "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> " + instruction + " </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
            + R(result) + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    // 1-based blocks of the replacement fixture.
    static readonly string[] TextBlocks =
    [
        P("60000001", R("Hello ") + R("Wor", Bold) + R("ld", BoldItalic) + R(" again"), "<w:pStyle w:val=\"Heading1\"/><w:jc w:val=\"center\"/>"),
        P("60000002", R("Picture ") + Drawing + R(" then World twice: World.")),
        "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>"
            + P("60000003", R("Cell World"), "<w:jc w:val=\"right\"/>") + "</w:tc></w:tr></w:tbl>",
        P("60000004", R("See ") + "<w:hyperlink r:id=\"rId11\" w:history=\"1\">" + R("World site", "<w:rStyle w:val=\"Hyperlink\"/>") + "</w:hyperlink>"),
        P("60000005", R("Field ") + Field("REF _Ref1 \\h", "World") + R(" end")),
        P("60000006", R("Tracked World ") + "<w:ins w:id=\"7\" w:author=\"Synthetic Reviewer\" w:date=\"2026-12-01T10:00:00Z\">" + R("inserted") + "</w:ins>"),
        P("60000007", R("Wo") + "<w:commentRangeStart w:id=\"0\"/>" + R("rld comment") + "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>"),
        P("60000008", R("Proofed Wor") + "<w:proofErr w:type=\"spellStart\"/>" + R("ld") + "<w:proofErr w:type=\"spellEnd\"/>"),
        P("60000009", "<w:r><w:t>Tab</w:t><w:tab/><w:t>World</w:t></w:r>"),
    ];

    static XElement BodyBlock(string path, int block) => Part(path, "word/document.xml").Root!.Element(W + "body")!.Elements().ElementAt(block - 1);

    static async Task TextReplacement(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "replace-source.docx");
        Create(path, blocks: TextBlocks, headerText: "World header");
        string revision = Revision(path);
        var found = Items(tools.FindWordText(path, "World", maxMatches: 1000));
        Check(found[0].GetProperty("matchCount").GetInt32() == 10, "find_word_text sees the same 10 body matches the replacement works on");

        string output = Fresh(directory, "replace-all");
        var data = Data(await tools.ReplaceWordText(path, output, revision, "World", "Earth"));
        var report = data.GetProperty("replacement");
        Check(report.GetProperty("matchCount").GetInt32() == 10 && report.GetProperty("replacedCount").GetInt32() == 7 && report.GetProperty("skippedCount").GetInt32() == 3, "replace all: 7 in-place replacements, 3 unsafe matches skipped");
        string[] reasons = report.GetProperty("skipped").EnumerateArray().Select(s => s.GetProperty("locator").GetString() + " " + s.GetProperty("reason").GetString()).ToArray();
        Check(reasons.Any(r => r.StartsWith(L(4)) && r.Contains("hyperlink")) == false && reasons.Any(r => r.StartsWith(L(5)) && r.Contains("field"))
            && reasons.Any(r => r.StartsWith(L(6)) && r.Contains("tracked revisions")) && reasons.Any(r => r.StartsWith(L(7)) && r.Contains("comment boundary"))
            && reasons.Count(r => r.StartsWith(L(2))) == 0, "skipped matches name the field, tracked revision and comment boundary" + " (" + string.Join(" | ", reasons) + ")");
        var texts = Texts(tools, output);
        Check(texts[0] == "Hello Earth again" && texts[1] == "Picture  then Earth twice: Earth." && texts[3] == "See Earth site" && texts[7] == "Proofed Earth" && texts[8] == "Tab\tEarth", "replaced text across runs, beside an image, inside a hyperlink, across proofErr and after a tab");
        var heading = BodyBlock(output, 1);
        var original = BodyBlock(path, 1);
        Check(XNode.DeepEquals(heading.Element(W + "pPr"), original.Element(W + "pPr")) && heading.Elements(W + "r").Count() == 3, "paragraph properties kept; the emptied run is removed");
        var earth = heading.Elements(W + "r").Single(r => r.Value == "Earth");
        Check(earth.Element(W + "rPr")!.Elements().Select(e => e.Name).SequenceEqual([W + "b"]) && heading.Elements(W + "r").First().Element(W + "rPr") is null, "replacement takes the formatting of the run where the match starts; other runs keep theirs");
        Check(BodyBlock(output, 2).Descendants(W + "drawing").Count() == 1 && BodyBlock(output, 4).Element(W + "hyperlink")!.Value == "Earth site", "image and hyperlink structure preserved");
        Check(Items(tools.ReadWord(output, format: "detailed"))[2].GetProperty("rows")[0].GetProperty("cells")[0].GetProperty("blocks")[0].GetProperty("text").GetString() == "Cell Earth", "table-cell text replaced");
        Preserved(path, output, [1, 2, 3, 4, 8, 9], "text replacement touches only paragraphs with replaced matches");
        var first = report.GetProperty("replacements")[0];
        Check(first.GetProperty("locator").GetString() == L(1) && first.GetProperty("offset").GetInt32() == 6 && first.GetProperty("outputOffset").GetInt32() == 6, "replacement locators and offsets reported");
        var twice = report.GetProperty("replacements").EnumerateArray().Where(r => r.GetProperty("locator").GetString() == L(2)).ToArray();
        Check(twice.Length == 2 && twice[1].GetProperty("offset").GetInt32() == 27 && twice[1].GetProperty("outputOffset").GetInt32() == 27, "second match in a paragraph reports its output offset");

        string lines = Fresh(directory, "replace-lines");
        var lineReport = Data(await tools.ReplaceWordText(path, lines, revision, "again", "line one\nline two\tend", mode: "first")).GetProperty("replacement");
        Check(Texts(tools, lines)[0] == "Hello World line one\nline two\tend" && BodyBlock(lines, 1).Descendants(W + "br").Count() == 1 && lineReport.GetProperty("replacements")[0].GetProperty("outputLength").GetInt32() == 21, "replacement text with line break and tab");

        string first1 = Fresh(directory, "replace-first");
        Data(await tools.ReplaceWordText(path, first1, revision, "world", "Mars", match: "ignoreCase", mode: "first"));
        Check(Texts(tools, first1)[0] == "Hello Mars again" && Texts(tools, first1)[1].Contains("World twice"), "mode first with ignoreCase replaces only the first match");
        string ranged = Fresh(directory, "replace-range");
        var rangedReport = Data(await tools.ReplaceWordText(path, ranged, revision, "World", "Venus", fromLocator: L(2), toLocator: L(3))).GetProperty("replacement");
        Check(rangedReport.GetProperty("replacedCount").GetInt32() == 3 && Texts(tools, ranged)[0] == "Hello World again", "fromLocator/toLocator bound the replacement to body blocks, including a table");
        string counted = Fresh(directory, "replace-counted");
        Data(await tools.ReplaceWordText(path, counted, revision, "twice", "two times", expectedCount: 1));
        Check(Texts(tools, counted)[1].Contains("two times"), "expectedCount equal to the match count replaces");
        string header = Fresh(directory, "replace-header");
        Data(await tools.ReplaceWordText(path, header, revision, "World header", "Earth header", scope: "all"));
        Check(Part(header, "word/header1.xml").Root!.Value == "Earth header", "scope all replaces in headers");
        Preserved(path, header, [], "header-only replacement leaves the body and footer unchanged", "word/header1.xml");

        var refused = new (string Label, Task<ModelContextProtocol.Protocol.CallToolResult> Call, string Code)[]
        {
            ("expectedCount differing from the match count", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "World", "Earth", expectedCount: 7), "match_count_mismatch"),
            ("first match inside a field", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "World", "Earth", mode: "first", fromLocator: L(5)), "unsafe_match"),
            ("text that is absent", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "Absent", "x"), "no_match"),
            ("only unsafe matches", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "inserted", "x"), "no_replaceable_match"),
            ("match crossing a hyperlink boundary", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "See World", "x"), "no_replaceable_match"),
            ("empty find", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "", "x"), "invalid_input"),
            ("control character in the replacement", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "World", "a\u0001"), "invalid_input"),
            ("locator range with scope all", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "World", "x", fromLocator: L(1), scope: "all"), "invalid_input"),
            ("unknown locator", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "World", "x", fromLocator: L(40)), "invalid_input"),
            ("unknown mode", tools.ReplaceWordText(path, Fresh(directory, "r"), revision, "World", "x", mode: "some"), "invalid_input"),
            ("stale revision", tools.ReplaceWordText(path, Fresh(directory, "r"), "sha256:stale", "World", "x"), "stale_revision"),
        };
        foreach (var (label, call, code) in refused)
            Error(await call, code, "replace_word_text " + label);
        Check(Directory.GetFiles(directory, "r-*.docx").Length == 0 && Revision(path) == revision, "refused replacements publish nothing and leave the source unchanged");
        string tracked = Path.Combine(directory, "replace-tracked.docx");
        Create(tracked, trackChanges: true);
        Error(await tools.ReplaceWordText(tracked, Fresh(directory, "r"), Revision(tracked), "Beta", "x"), "unsupported_edit", "replace_word_text with Track Changes on", "Track Changes");

        string work = Path.Combine(directory, "replace-work.docx");
        Data(await tools.CreateWorkingCopy(path, work, revision));
        var same = Data(await tools.ReplaceWordText(work, work, revision, "again", "anew", overwrite: true));
        Check(Revision(same.GetProperty("checkpoint").GetProperty("path").GetString()!) == revision && Texts(tools, work)[0] == "Hello World anew", "same-copy replacement retains the exact checkpoint");
    }

    static async Task TemplateFill(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "fill-source.docx");
        Create(path, blocks:
        [
            P("70000001", R("Dear {{na") + R("me}},", Bold)),
            P("70000002", R("Total: {{ amount }} for {{name}} and {{unknown}}.")),
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>"
                + P("70000003", R("{{address}}")) + "</w:tc></w:tr></w:tbl>",
            P("70000004", R("Field ") + Field("DOCPROPERTY Company", "{{company}}")),
        ], headerText: "{{company}} header", footerPrefix: "{{company}} page ");
        string revision = Revision(path);
        var values = new Dictionary<string, string> { ["name"] = "Ada", ["amount"] = "42.00", ["address"] = "1 Synthetic Way\nExample Town", ["company"] = "Example Ltd", ["extra"] = "unused" };

        var refusal = Error(await tools.FillWordTemplate(path, Fresh(directory, "fill-refused"), revision, values), "unresolved_placeholders", "unresolved placeholders without allowUnresolved");
        string message = refusal.GetProperty("message").GetString()!;
        Check(message.Contains("{{unknown}} has no value") && message.Contains("inside a field"), "refusal names the placeholder without a value and the one inside a field");

        string output = Fresh(directory, "fill");
        var report = Data(await tools.FillWordTemplate(path, output, revision, values, allowUnresolved: true)).GetProperty("fill");
        Check(report.GetProperty("found").GetInt32() == 8 && report.GetProperty("replacedCount").GetInt32() == 6, "fill replaces 6 of 8 placeholders");
        Check(report.GetProperty("missing")[0].GetProperty("key").GetString() == "unknown" && report.GetProperty("unused").EnumerateArray().Single().GetString() == "extra"
            && report.GetProperty("skipped").EnumerateArray().Single().GetProperty("reason").GetString()!.Contains("field"), "fill reports missing values, unused keys and unsafe positions");
        var texts = Texts(tools, output);
        Check(texts[0] == "Dear Ada," && texts[1] == "Total: 42.00 for Ada and {{unknown}}." && texts[3] == "Field {{company}}", "body placeholders filled, including one split across runs and one with spaces");
        Check(BodyBlock(output, 1).Elements(W + "r").First().Element(W + "rPr") is null, "a split placeholder takes the formatting of the run where it starts");
        var cell = Items(tools.ReadWord(output, format: "detailed"))[2].GetProperty("rows")[0].GetProperty("cells")[0].GetProperty("blocks")[0].GetProperty("text").GetString();
        Check(cell == "1 Synthetic Way\nExample Town" && BodyBlock(output, 3).Descendants(W + "br").Count() == 1, "table-cell placeholder filled with a line break");
        Check(Part(output, "word/header1.xml").Root!.Value == "Example Ltd header" && Part(output, "word/footer1.xml").Root!.Value.StartsWith("Example Ltd page ", StringComparison.Ordinal)
            && Part(output, "word/footer1.xml").Descendants(W + "fldChar").Count() == 3, "header and footer placeholders filled; the footer PAGE field kept");
        Preserved(path, output, [1, 2, 3], "fill touches only paragraphs holding filled placeholders", "word/header1.xml", "word/footer1.xml");

        Error(await tools.FillWordTemplate(path, Fresh(directory, "fill-bad"), revision, new() { ["bad key"] = "x" }), "invalid_input", "fill_word_template placeholder key with a space");
        Error(await tools.FillWordTemplate(path, Fresh(directory, "fill-bad"), revision, new() { ["name"] = "a\u0007" }), "invalid_input", "fill_word_template value with a control character");
        Error(await tools.FillWordTemplate(path, Fresh(directory, "fill-bad"), revision, new Dictionary<string, string>()), "invalid_input", "fill_word_template without values");
        string none = Path.Combine(directory, "fill-none.docx");
        Create(none);
        var empty = Data(await tools.FillWordTemplate(none, Fresh(directory, "fill-none-out"), Revision(none), new() { ["name"] = "x" })).GetProperty("fill");
        Check(empty.GetProperty("found").GetInt32() == 0 && empty.GetProperty("unused")[0].GetString() == "name", "a document without placeholders reports every key as unused");
        _ = JsonSerializer.Serialize(empty);
    }
}
