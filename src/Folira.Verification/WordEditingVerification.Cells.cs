using System.Xml.Linq;
using static Folira.WordSyntheticFixtures;

namespace Folira;

// Goal 4: edit_word inside table cells.
public static partial class WordEditingVerification
{
    static string Cell(string content, string? properties = null)
        => "<w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/>" + properties + "</w:tcPr>" + content + "</w:tc>";

    static string Grid(params string[] rows)
        => "<w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/><w:gridCol w:w=\"4680\"/></w:tblGrid>"
            + string.Concat(rows.Select(r => "<w:tr>" + r + "</w:tr>")) + "</w:tbl>";

    static readonly string[] CellBlocksFixture =
    [
        P("80000001", R("Before table")),
        Grid(
            Cell(P("80000011", R("A1 first")) + P("80000012", R("A1 second"))) + Cell(P("80000013", R("B1"), "<w:jc w:val=\"right\"/>")),
            Cell(P("80000021", R("Merged top")), "<w:vMerge w:val=\"restart\"/>") + Cell(P("80000022", "<w:commentRangeStart w:id=\"0\"/>" + R("B2 commented") + "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>")),
            Cell(P("80000031", ""), "<w:vMerge/>") + Cell(Grid(Cell(P("80000041", R("Nested")))) + P("80000032", R("After nested")))),
        P("80000002", R("After table")),
    ];

    static string C(int row, int cell, int? block = null) => L(2) + $"/row/{row}/cell/{cell}" + (block is null ? "" : "/block/" + block);

    static string[] CellTexts(Tools tools, string path, int row, int cell)
        => Items(tools.ReadWord(path, format: "detailed"))[1].GetProperty("rows")[row - 1].GetProperty("cells")[cell - 1].GetProperty("blocks").EnumerateArray()
            .Select(b => b.TryGetProperty("text", out var t) ? t.GetString()! : "<" + b.GetProperty("type").GetString() + ">").ToArray();

    static XElement TableCell(string path, int row, int cell)
        => Part(path, "word/document.xml").Root!.Element(W + "body")!.Elements(W + "tbl").First().Elements(W + "tr").ElementAt(row - 1).Elements(W + "tc").ElementAt(cell - 1);

    static async Task TableCells(Tools tools, string directory)
    {
        string path = Path.Combine(directory, "cells-source.docx");
        Create(path, blocks: CellBlocksFixture);
        string revision = Revision(path);

        string edited = Fresh(directory, "cells-edit");
        Data(await tools.EditWord(path, edited, revision,
        [
            new(C(1, 1, 1), new("paragraph", "A1 replaced")),
            new(C(1, 1, 2), action: "insertAfter", blocks: [new("bullet", "A1 bullet"), new("heading", "A1 heading", level: 3)]),
            new(C(1, 1, 1), action: "insertBefore", blocks: [new("paragraph", runs: [new("Bold start", bold: true)])]),
            new(C(1, 2), new("paragraph", "B1 whole cell")),
            new(C(3, 2, 1) + "/row/1/cell/1/block/1", new("paragraph", "Nested replaced")),
        ]));
        Check(CellTexts(tools, edited, 1, 1).SequenceEqual(["Bold start", "A1 replaced", "A1 second", "A1 bullet", "A1 heading"]), "replace, insertBefore and insertAfter inside a table cell keep request order");
        Check(CellTexts(tools, edited, 1, 2).SequenceEqual(["B1 whole cell"]) && TableCell(edited, 1, 2).Element(W + "p")!.Element(W + "pPr")!.Element(W + "jc") is not null, "whole-cell replacement keeps the cell's paragraph properties");
        Check(XNode.DeepEquals(TableCell(edited, 2, 2), TableCell(path, 2, 2)) && XNode.DeepEquals(TableCell(edited, 3, 1), TableCell(path, 3, 1)), "untargeted cells stay node-for-node equal");
        var nested = TableCell(edited, 3, 2);
        Check(nested.Descendants(W + "t").Select(t => t.Value).SequenceEqual(["Nested replaced", "After nested"]), "edit inside a nested table");
        Check(XNode.DeepEquals(TableCell(edited, 1, 1).Element(W + "tcPr"), TableCell(path, 1, 1).Element(W + "tcPr")), "cell properties are kept");
        Preserved(path, edited, [2], "cell edits leave blocks outside the table unchanged", "word/numbering.xml", "word/styles.xml", "[Content_Types].xml", "word/_rels/document.xml.rels");

        var invalid = new (string Label, WordEdit[] Edits, string Code)[]
        {
            ("deleting a cell", [new(C(1, 2), action: "delete")], "invalid_input"),
            ("inserting relative to a cell", [new(C(1, 2), action: "insertAfter", blocks: [new("paragraph", "x")])], "invalid_input"),
            ("deleting the only paragraph of a cell", [new(C(1, 2, 1), action: "delete")], "invalid_input"),
            ("deleting every paragraph of a cell", [new(C(1, 1, 1), action: "delete"), new(C(1, 1, 2), action: "delete")], "invalid_input"),
            ("leaving a cell that ends with a nested table", [new(C(3, 2, 2), action: "delete")], "invalid_input"),
            ("a table block inside a cell", [new(C(1, 2, 1), new("table", rows: [["x"]]))], "invalid_input"),
            ("a row beyond the table", [new(C(9, 1, 1), new("paragraph", "x"))], "invalid_input"),
            ("a cell beyond the row", [new(C(1, 9), new("paragraph", "x"))], "invalid_input"),
            ("rows of a paragraph", [new(L(1) + "/row/1/cell/1/block/1", new("paragraph", "x"))], "invalid_input"),
            ("replacing a table and a block inside it", [new(L(2), action: "delete"), new(C(1, 1, 1), new("paragraph", "x"))], "conflicting_edits"),
            ("replacing a cell and a block inside it", [new(C(1, 1), new("paragraph", "x")), new(C(1, 1, 2), action: "insertAfter", blocks: [new("paragraph", "y")])], "conflicting_edits"),
            ("two replacements of one cell block", [new(C(1, 1, 1), new("paragraph", "x")), new(C(1, 1, 1), action: "delete")], "conflicting_edits"),
            ("a vertically merged continuation cell", [new(C(3, 1), new("paragraph", "x"))], "unsupported_edit"),
            ("a cell paragraph anchoring a comment", [new(C(2, 2, 1), new("paragraph", "x"))], "unsupported_edit"),
            ("a whole cell holding a comment anchor", [new(C(2, 2), new("paragraph", "x"))], "unsupported_edit"),
        };
        foreach (var (label, edits, code) in invalid)
        {
            string output = Fresh(directory, "cells-refused");
            Error(await tools.EditWord(path, output, revision, edits), code, "cell edit: " + label);
            Check(!File.Exists(output), "cell edit: " + label + " publishes no output");
        }
        string merged = Fresh(directory, "cells-merged-top");
        Data(await tools.EditWord(path, merged, revision, [new(C(2, 1), new("paragraph", "Merged replaced"))]));
        Check(CellTexts(tools, merged, 2, 1).SequenceEqual(["Merged replaced"]) && TableCell(merged, 2, 1).Element(W + "tcPr")!.Element(W + "vMerge") is not null, "the first cell of a vertical merge can be replaced and keeps its merge");
    }
}
