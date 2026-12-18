using System.Text.Json;
using static Folira.WordSyntheticFixtures;

namespace Folira;

// Goal 5: read_word includeRevisions.
public static partial class WordEditingVerification
{
    const string Reviewer = "w:author=\"Synthetic Reviewer\" w:date=\"2026-12-02T09:00:00Z\"";

    static async Task TrackedChanges(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "revisions.docx");
        Create(path, blocks:
        [
            BodyBlocks[Revised - 1],
            P("90000002", R("Plain paragraph without changes.")),
            P("90000003", $"<w:moveFrom w:id=\"20\" {Reviewer}>" + R("Moved ") + "</w:moveFrom>" + R("stays ") + $"<w:moveTo w:id=\"21\" {Reviewer}>" + R("Moved ") + "</w:moveTo>"),
            P("90000004", "<w:r><w:rPr><w:b/><w:rPrChange w:id=\"22\" " + Reviewer + "><w:rPr/></w:rPrChange></w:rPr><w:t>Now bold</w:t></w:r>",
                "<w:jc w:val=\"center\"/><w:rPr><w:ins w:id=\"23\" " + Reviewer + "/></w:rPr><w:pPrChange w:id=\"24\" " + Reviewer + "><w:pPr/></w:pPrChange>"),
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>"
                + P("90000005", R("Cell ") + $"<w:del w:id=\"25\" {Reviewer}><w:r><w:delText>old</w:delText></w:r></w:del>" + $"<w:ins w:id=\"26\" {Reviewer}>" + R("new") + "</w:ins>") + "</w:tc></w:tr></w:tbl>",
        ]);
        string revision = Revision(path);
        var plain = Items(tools.ReadWord(path));
        Check(plain.EnumerateArray().All(b => !b.TryGetProperty("revisions", out _)) && plain[0].GetProperty("text").GetString() == "Epsilon added paragraph with revisions.", "default read_word output has no revision view");

        var items = Items(tools.ReadWord(path, includeRevisions: true));
        var first = items[0];
        Check(first.GetProperty("acceptedText").GetString() == "Epsilon added paragraph with revisions." && first.GetProperty("originalText").GetString() == "Epsilon removed paragraph with revisions."
            && first.GetProperty("text").GetString() == "Epsilon added paragraph with revisions.", "accepted and original text of a paragraph with an insertion and a deletion");
        var changes = first.GetProperty("revisions");
        Check(changes.GetArrayLength() == 2 && changes[0].GetProperty("type").GetString() == "deletion" && changes[0].GetProperty("text").GetString() == "removed "
            && changes[0].GetProperty("author").GetString() == "Synthetic Reviewer" && changes[0].GetProperty("date").GetString() == "2026-12-01T10:00:00Z"
            && changes[0].GetProperty("offset").GetInt32() == 8 && changes[0].GetProperty("offsetIn").GetString() == "originalText"
            && changes[1].GetProperty("type").GetString() == "insertion" && changes[1].GetProperty("offsetIn").GetString() == "acceptedText"
            && changes[0].GetProperty("locator").GetString() == L(1) + "/revision/1", "each change has type, author, date, text, offset and locator");
        Check(!items[1].TryGetProperty("revisions", out _), "a paragraph without changes gets no revision view");
        var moved = items[2];
        Check(moved.GetProperty("acceptedText").GetString() == "stays Moved " && moved.GetProperty("originalText").GetString() == "Moved stays "
            && moved.GetProperty("revisions").EnumerateArray().Select(r => r.GetProperty("type").GetString()).SequenceEqual(["moveFrom", "moveTo"]), "moves appear in both views at their own positions");
        var formatted = items[3].GetProperty("revisions").EnumerateArray().Select(r => r.GetProperty("type").GetString()).ToArray();
        Check(formatted.SequenceEqual(["paragraphMarkInsertion", "paragraphPropertiesChange", "formatChange"]) && items[3].GetProperty("revisions")[2].GetProperty("text").GetString() == "Now bold", "paragraph-mark, paragraph-property and run-format changes are listed");
        // Lean default: a cell paragraph with a revision view is a block object, not plain text.
        var cell = items[4].GetProperty("rows")[0][0].GetProperty("blocks")[0];
        Check(cell.GetProperty("acceptedText").GetString() == "Cell new" && cell.GetProperty("originalText").GetString() == "Cell old" && cell.GetProperty("revisions")[0].GetProperty("locator").GetString()!.Contains("/row/1/cell/1/block/1/revision/1"), "table-cell paragraphs carry the revision view");
        var detailedCell = Items(tools.ReadWord(path, includeRevisions: true, format: "detailed"))[4].GetProperty("rows")[0].GetProperty("cells")[0].GetProperty("blocks")[0];
        Check(detailedCell.GetProperty("acceptedText").GetString() == "Cell new" && detailedCell.GetProperty("originalText").GetString() == "Cell old" && detailedCell.GetProperty("revisions")[0].GetProperty("locator").GetString()!.Contains("/row/1/cell/1/block/1/revision/1")
            && detailedCell.GetProperty("revisions").GetRawText() == cell.GetProperty("revisions").GetRawText(), "detailed table-cell paragraphs carry the same revision view");

        var page = Data(tools.ReadWord(path, pageSize: 2, includeRevisions: true)).GetProperty("result");
        string next = page.GetProperty("pagination").Next()!;
        Error(tools.ReadWord(path, pageSize: 2, continuation: next), "invalid_cursor", "a continuation reused without includeRevisions");
        Check(Items(tools.ReadWord(path, pageSize: 2, continuation: next, includeRevisions: true))[0].TryGetProperty("revisions", out _), "a continuation with includeRevisions keeps the view");
        Error(await tools.EditWord(path, Fresh(directory, "revisions-edit"), revision, [new(L(1), new("paragraph", "x"))]), "unsupported_edit", "editing a block with revisions stays refused", "tracked revisions");
        Check(Revision(path) == revision, "the revision view is read-only");
        _ = JsonSerializer.Serialize(items);
    }
}
