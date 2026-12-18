using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;

namespace Folira;

// Word read formats: the lean default (table rows as arrays of cell text, sparse cell objects,
// derived locators) against format detailed, and pages that split a large table block between
// whole rows.
public static partial class ReadingVerification
{
    static string FileRevision(string path) => "sha256:" + Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();

    static void EditBody(string path, Action<XElement> edit)
    {
        using var z = ZipFile.Open(path, ZipArchiveMode.Update);
        XDocument xml;
        using (var stream = z.GetEntry("word/document.xml")!.Open()) xml = XDocument.Load(stream);
        edit(xml.Root!.Element(ReadingPackage.W + "body")!);
        ReadingFixtures.Put(z, "word/document.xml", xml.ToString(SaveOptions.DisableFormatting));
    }

    // Every page of a Word body read, following pagination.next.
    static List<JsonElement> WordPages(Tools tools, string path, int startBlock = 1, int count = 100, int? maxPageBytes = null, string format = "table", int pageSize = 100)
    {
        var pages = new List<JsonElement>();
        string? next = null;
        do
        {
            var result = Result(tools.ReadWord(path, startBlock, count, pageSize, next, maxPageBytes: maxPageBytes, format: format)).GetProperty("result");
            pages.Add(result);
            next = result.GetProperty("pagination").Next();
        }
        while (next is not null && pages.Count < 500);
        return pages;
    }

    static int FirstRow(JsonElement item) => item.TryGetProperty("firstRow", out var first) ? first.GetInt32() : 1;

    // The items array size the page budget counts: brackets, commas and each item's JSON.
    static int ItemsBytes(JsonElement page) => System.Text.Encoding.UTF8.GetByteCount(page.GetProperty("items").GetRawText());

    // Every derived lean locator of a lean table (rows at their true index), recursing into nested tables.
    static IEnumerable<string> LeanLocators(string table, JsonElement rows, int firstRow)
    {
        int r = firstRow;
        foreach (var row in rows.EnumerateArray())
        {
            int c = 0;
            foreach (var cell in row.EnumerateArray())
            {
                string loc = $"{table}/row/{r}/cell/{++c}";
                yield return loc;
                if (cell.ValueKind == JsonValueKind.Object && cell.TryGetProperty("blocks", out var blocks))
                {
                    int k = 0;
                    foreach (var block in blocks.EnumerateArray())
                    {
                        k++;
                        if (block.ValueKind == JsonValueKind.Object && block.GetProperty("type").GetString() == "table")
                            foreach (var nested in LeanLocators($"{loc}/block/{k}", block.GetProperty("rows"), 1))
                                yield return nested;
                    }
                }
            }
            r++;
        }
    }

    // Every cell locator of a detailed table, recursing into nested tables.
    static IEnumerable<string> DetailedLocators(JsonElement table)
    {
        foreach (var row in table.GetProperty("rows").EnumerateArray())
            foreach (var cell in row.GetProperty("cells").EnumerateArray())
            {
                yield return cell.GetProperty("locator").GetString()!;
                foreach (var block in cell.GetProperty("blocks").EnumerateArray())
                    if (block.GetProperty("type").GetString() == "table")
                        foreach (var nested in DetailedLocators(block))
                            yield return nested;
            }
    }

    static async Task WordTableFormatsAsync(string directory, Tools tools)
    {
        const string body = "word/document.xml#body/block/";
        // 1. Size: a 50 x 13 table of short text cells, and a prose document.
        string grid = Path.Combine(directory, "word-grid.docx");
        var gridRows = Enumerable.Range(1, 50).Select(r => Enumerable.Range(1, 13).Select(c => r == 1 ? "H" + c : c == 1 ? "No" + r : (r * c % 97).ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray()).ToArray();
        Result(await tools.CreateWord(grid, new([new("paragraph", "Grid"), new("table", rows: gridRows)])));
        var leanGrid = Items(tools.ReadWord(grid, maxPageBytes: 220000))[1];
        var detailedGrid = Items(tools.ReadWord(grid, maxPageBytes: 220000, format: "detailed"))[1];
        int leanBytes = leanGrid.GetRawText().Length, detailedBytes = detailedGrid.GetRawText().Length;
        Console.WriteLine(FormattableString.Invariant($"MEASURE: Word table block 50x13 short text cells: lean {leanBytes} bytes, detailed {detailedBytes} bytes ({(double)detailedBytes / leanBytes:0.0}x)"));
        Check(detailedBytes >= 6 * leanBytes, "the lean table block is at least 6x smaller than the detailed one");
        Check(leanGrid.GetProperty("locator").GetString() == body + "2" && leanGrid.GetProperty("type").GetString() == "table" && leanGrid.GetProperty("rows").GetArrayLength() == 50
            && leanGrid.GetProperty("rows").EnumerateArray().Select((row, r) => row.EnumerateArray().Select(c => c.GetString()).SequenceEqual(gridRows[r])).All(same => same)
            && !leanGrid.TryGetProperty("firstRow", out _) && !leanGrid.TryGetProperty("rowCount", out _),
            "a plain lean table is rows of cell text with only the block locator; a whole block has no firstRow or rowCount");
        Check(LeanLocators(body + "2", leanGrid.GetProperty("rows"), 1).SequenceEqual(DetailedLocators(detailedGrid)), "derived lean cell locators equal the detailed ones for every cell");
        string prose = Path.Combine(directory, "word-prose.docx");
        Result(await tools.CreateWord(prose, new([.. Enumerable.Range(1, 40).SelectMany(i => new WordBlock[] { new("heading", "Section " + i, i % 3 + 1), new("paragraph", "Synthetic prose paragraph " + i + " with an ordinary sentence of moderate length about review status.") })])));
        string leanProse = Items(tools.ReadWord(prose, maxPageBytes: 220000)).GetRawText(), detailedProse = Items(tools.ReadWord(prose, maxPageBytes: 220000, format: "detailed")).GetRawText();
        Console.WriteLine(FormattableString.Invariant($"MEASURE: Word prose document (80 headings/paragraphs): lean {leanProse.Length} bytes, detailed (previous default) {detailedProse.Length} bytes ({100.0 * (detailedProse.Length - leanProse.Length) / detailedProse.Length:0}% smaller)"));
        var proseItems = Items(tools.ReadWord(prose, maxPageBytes: 220000));
        Check(proseItems.EnumerateArray().All(i => !i.TryGetProperty("images", out _) && !i.TryGetProperty("unsupported", out _) && i.TryGetProperty("locator", out _) && i.TryGetProperty("text", out _))
            && Items(tools.ReadWord(prose, format: "detailed"))[1].GetProperty("images").GetArrayLength() == 0, "lean paragraphs omit empty images and unsupported lists; detailed keeps them");
        string headed = Path.Combine(directory, "word-headed.docx");
        Result(await tools.CreateWord(headed, new([new("paragraph", "Body")], header: "Synthetic header")));
        var leanHeader = Items(tools.ReadWordParts(headed, ["header"]))[1].GetProperty("blocks")[0];
        var detailedHeader = Items(tools.ReadWordParts(headed, ["header"], format: "detailed"))[1].GetProperty("blocks")[0];
        Check(leanHeader.GetProperty("text").GetString() == "Synthetic header" && !leanHeader.TryGetProperty("images", out _) && detailedHeader.GetProperty("images").GetArrayLength() == 0,
            "header, footer and note blocks follow the format too");
        var compared = Items(tools.CompareWord(prose, grid, count: 1))[0];
        Check(compared.GetProperty("left").GetProperty("text").GetString() == "Section 1" && !compared.GetProperty("left").TryGetProperty("images", out _) && !compared.GetProperty("right").TryGetProperty("unsupported", out _)
            && compared.GetProperty("left").TryGetProperty("locator", out _), "compare keeps the detailed block shape without empty images and unsupported lists");

        // 2. Cell features stay visible: gridSpan, vertical merge, image, several paragraphs, a heading, a nested table, a short row, an empty cell.
        string image = Path.Combine(directory, "word-table-pixel.png");
        WritingVerification.WriteColorFixture(image);
        string rich = Path.Combine(directory, "word-rich-table.docx");
        Result(await tools.CreateWord(rich, new([new("paragraph", "Before"), new("image", imagePath: image, expectedImageRevision: FileRevision(image), widthInches: .5, heightInches: .5),
            new("table", rows: [["A1", "A2", "A3"], ["B1", "B2", "B3"], ["C1", "C2", "C3"], ["D1", "D2", "D3"]]), new("paragraph", "After")])));
        var W = ReadingPackage.W;
        EditBody(rich, b =>
        {
            var picture = b.Elements(W + "p").Single(p => p.Descendants(W + "drawing").Any());
            picture.Remove();
            var rows = b.Element(W + "tbl")!.Elements(W + "tr").ToArray();
            XElement Cell(int r, int c) => rows[r].Elements(W + "tc").ElementAt(c);
            XElement Props(XElement tc) => tc.Element(W + "tcPr") ?? new XElement(W + "tcPr").Also(tc.AddFirst);
            Props(Cell(0, 0)).Add(new XElement(W + "gridSpan", new XAttribute(W + "val", 2)));
            Cell(0, 1).Remove();
            Props(Cell(1, 2)).Add(new XElement(W + "vMerge", new XAttribute(W + "val", "restart")));
            Props(Cell(2, 2)).Add(new XElement(W + "vMerge"));
            Cell(2, 2).Elements(W + "p").Single().ReplaceWith(new XElement(W + "p"));
            Cell(1, 0).Add(new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "B1 second"))));
            Cell(1, 1).Add(picture);
            Cell(2, 0).Elements(W + "p").Single().ReplaceWith(new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "outlineLvl", new XAttribute(W + "val", 1))), new XElement(W + "r", new XElement(W + "t", "C1 heading"))));
            Cell(2, 1).Add(new XElement(W + "tbl", new XElement(W + "tblGrid", new XElement(W + "gridCol"), new XElement(W + "gridCol")),
                new XElement(W + "tr", new XElement(W + "tc", new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "N1")))), new XElement(W + "tc", new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "N2")))))),
                new XElement(W + "p"));
            Cell(3, 2).Remove();
            Cell(3, 1).Elements(W + "p").Single().ReplaceWith(new XElement(W + "p"));
        });
        string richRevision = FileRevision(rich);
        var richLean = Items(tools.ReadWord(rich));
        var richDetailed = Items(tools.ReadWord(rich, format: "detailed"));
        var lean = richLean[1].GetProperty("rows");
        string tableLocator = body + "2";
        Console.WriteLine("MEASURE: lean table with merge, image and nested table: " + richLean[1].GetRawText());
        Check(lean[0].GetArrayLength() == 2 && lean[0][0].GetProperty("gridSpan").GetInt32() == 2 && lean[0][0].GetProperty("text").GetString() == "A1" && lean[0][1].GetString() == "A3",
            "a spanned cell is {gridSpan, text}; the cell after it keeps its position index");
        Check(lean[1][0].GetProperty("blocks").EnumerateArray().Select(b => b.GetString()).SequenceEqual(["B1", "B1 second"]), "a cell with several plain paragraphs lists them in blocks, so /block/k is derivable");
        var cellImage = lean[1][1].GetProperty("blocks");
        Check(cellImage.GetArrayLength() == 2 && cellImage[0].GetString() == "B2" && cellImage[1].GetProperty("type").GetString() == "paragraph" && !cellImage[1].TryGetProperty("locator", out _)
            && cellImage[1].GetProperty("images")[0].GetProperty("locator").GetString() == tableLocator + "/row/2/cell/2/block/2/image/1" && cellImage[1].GetProperty("images")[0].GetProperty("supported").GetBoolean(),
            "an image in a cell is a block object with its image metadata");
        var extracted = await tools.ReadWordImage(rich, cellImage[1].GetProperty("images")[0].GetProperty("relationshipId").GetString()!, richRevision);
        Check(extracted.IsError != true && extracted.Content.OfType<ModelContextProtocol.Protocol.ImageContentBlock>().Any(), "read_word_image extracts a cell image by the relationshipId of the lean output");
        Check(lean[1][2].GetProperty("verticalMerge").GetString() == "restart" && lean[1][2].GetProperty("text").GetString() == "B3" && lean[2][2].GetProperty("verticalMerge").GetString() == "continue" && lean[2][2].GetProperty("text").GetString() == "",
            "vertical merges are cell objects with verticalMerge");
        Check(lean[2][0].GetProperty("blocks")[0].GetProperty("type").GetString() == "heading" && lean[2][0].GetProperty("blocks")[0].GetProperty("headingLevel").GetInt32() == 2, "a heading paragraph in a cell keeps type and level");
        var nested = lean[2][1].GetProperty("blocks");
        Check(nested[0].GetString() == "C2" && nested[1].GetProperty("type").GetString() == "table" && !nested[1].TryGetProperty("locator", out _) && nested[1].GetProperty("rows")[0].EnumerateArray().Select(c => c.GetString()).SequenceEqual(["N1", "N2"]) && nested[2].GetString() == "",
            "a nested table keeps the lean shape inside the cell's blocks");
        Check(lean[3].GetArrayLength() == 2 && lean[3][0].GetString() == "D1" && lean[3][1].GetString() == "", "a short row has fewer cells and an empty cell is \"\"");
        var derived = LeanLocators(tableLocator, lean, 1).ToArray();
        Check(derived.SequenceEqual(DetailedLocators(richDetailed[1])) && derived.Contains(tableLocator + "/row/3/cell/2/block/2/row/1/cell/2"),
            "derived locators equal the detailed ones with merged cells, short rows and nested tables");
        // Derived locators are accepted by edit_word and replace_word_text exactly like detailed ones.
        string merged = Path.Combine(directory, "word-rich-edit.docx");
        Result(await tools.EditWord(rich, merged, richRevision, [new(tableLocator + "/row/1/cell/2", new("paragraph", "A3 edited")), new(tableLocator + "/row/3/cell/2/block/2/row/1/cell/2/block/1", new("paragraph", "N2 edited"))]));
        var mergedRows = Items(tools.ReadWord(merged))[1].GetProperty("rows");
        Check(mergedRows[0][1].GetString() == "A3 edited" && mergedRows[2][1].GetProperty("blocks")[1].GetProperty("rows")[0][1].GetString() == "N2 edited",
            "edit_word accepts derived locators after a spanned cell and inside a nested table");
        string replaced = Path.Combine(directory, "word-rich-replace.docx");
        Result(await tools.ReplaceWordText(rich, replaced, richRevision, "second", "2nd", fromLocator: tableLocator + "/row/2/cell/1/block/2", toLocator: tableLocator + "/row/2/cell/1/block/2"));
        Check(Items(tools.ReadWord(replaced))[1].GetProperty("rows")[1][0].GetProperty("blocks")[1].GetString() == "B1 2nd", "replace_word_text accepts a derived cell paragraph locator");
        var richRuns = Items(tools.ReadWord(rich, includeRuns: true))[1].GetProperty("rows");
        Check(richRuns[0][1].GetProperty("blocks")[0].GetProperty("runs")[0].GetProperty("text").GetString() == "A3" && richRuns[0][1].GetProperty("blocks")[0].GetProperty("text").GetString() == "A3",
            "with includeRuns a cell paragraph is a block object carrying its runs");

        // 3. Row paging: a 120-row table block among paragraphs, read with small page budgets.
        string big = Path.Combine(directory, "word-big-table.docx");
        var bigRows = Enumerable.Range(1, 120).Select(r => new[] { "Row " + r, "Status of synthetic item " + r, r % 7 == 0 ? "" : "Owner " + r % 5, "Note " + new string('x', r % 9) }).ToArray();
        Result(await tools.CreateWord(big, new([new("paragraph", "Intro"), new("table", rows: gridRows[..12]), new("paragraph", "Middle"), new("table", rows: bigRows), new("paragraph", "End")])));
        var whole = Items(tools.ReadWord(big, maxPageBytes: 220000));
        var wholeDetailed = Items(tools.ReadWord(big, maxPageBytes: 220000, format: "detailed"));
        foreach (var (format, budget) in new[] { ("table", 1024), ("table", 3000), ("detailed", 6000) })
        {
            var pages = WordPages(tools, big, maxPageBytes: budget, format: format);
            var items = pages.SelectMany(p => p.GetProperty("items").EnumerateArray()).ToList();
            var order = items.Select(i => i.GetProperty("locator").GetString()!).Distinct().ToArray();
            Check(order.SequenceEqual(Enumerable.Range(1, 5).Select(i => body + i)), $"{format}/{budget}: every block appears, in order, across {pages.Count} pages");
            Check(pages.All(p => ItemsBytes(p) <= budget || p.GetProperty("items").GetArrayLength() == 1 && p.GetProperty("items")[0].GetProperty("rows").GetArrayLength() == 1)
                && pages.Any(p => p.GetProperty("items").GetArrayLength() > 1),
                $"{format}/{budget}: every page stays within the budget unless it holds a single row; blocks share pages");
            var wholeItems = format == "table" ? whole : wholeDetailed;
            foreach (int block in new[] { 2, 4 })
            {
                var parts = items.Where(i => i.GetProperty("locator").GetString() == body + block).ToArray();
                var rows = parts.SelectMany(p => p.GetProperty("rows").EnumerateArray()).Select(r => r.GetRawText()).ToArray();
                var expected = wholeItems[block - 1].GetProperty("rows").EnumerateArray().Select(r => r.GetRawText()).ToArray();
                bool contiguous = true;
                int at = 1;
                foreach (var part in parts)
                {
                    contiguous &= FirstRow(part) == at && (parts.Length == 1 ? !part.TryGetProperty("rowCount", out _) : part.GetProperty("rowCount").GetInt32() == expected.Length);
                    at += part.GetProperty("rows").GetArrayLength();
                }
                Check(rows.SequenceEqual(expected) && contiguous && (block == 2 || parts.Length > 1),
                    $"{format}/{budget}: table block {block} pages through all {expected.Length} rows exactly once, in order, in {parts.Length} parts with firstRow and rowCount");
                if (format == "detailed")
                    Check(parts.All(p => p.GetProperty("rows").EnumerateArray().Select((row, i) => row.GetProperty("locator").GetString() == $"{body}{block}/row/{FirstRow(p) + i}").All(ok => ok)),
                        $"detailed/{budget}: rows of partial items keep their own locators at the true row index");
                else
                    Check(parts.SelectMany(p => LeanLocators(body + block, p.GetProperty("rows"), FirstRow(p))).SequenceEqual(DetailedLocators(wholeDetailed[block - 1])),
                        $"table/{budget}: locators derived with firstRow equal the detailed ones of block {block}");
            }
        }
        // startBlock/count select whole blocks; a split block still counts as one.
        var only = WordPages(tools, big, startBlock: 4, count: 1, maxPageBytes: 2000);
        Check(only.Count > 3 && only.SelectMany(p => p.GetProperty("items").EnumerateArray()).All(i => i.GetProperty("locator").GetString() == body + "4") && !only[^1].GetProperty("pagination").GetProperty("hasMore").GetBoolean(),
            "startBlock 4 count 1 pages only through that table block's rows");
        var window = WordPages(tools, big, startBlock: 3, count: 2, maxPageBytes: 2000).SelectMany(p => p.GetProperty("items").EnumerateArray()).Select(i => i.GetProperty("locator").GetString()).Distinct();
        Check(window.SequenceEqual([body + "3", body + "4"]), "startBlock 3 count 2 covers the paragraph and every part of the table, not block 5");
        // A partial page's derived locator edits the true row.
        var firstPage = Result(tools.ReadWord(big, 4, 1, maxPageBytes: 2000)).GetProperty("result");
        string next = firstPage.GetProperty("pagination").Next()!;
        var secondPart = Result(tools.ReadWord(big, 4, 1, continuation: next, maxPageBytes: 2000)).GetProperty("result").GetProperty("items")[0];
        int trueRow = FirstRow(secondPart);
        Check(trueRow > 1 && secondPart.GetProperty("rows")[0][0].GetString() == "Row " + trueRow, "a continued part starts at its firstRow");
        string edited = Path.Combine(directory, "word-big-edit.docx");
        string bigRevision = FileRevision(big);
        Result(await tools.EditWord(big, edited, bigRevision, [new($"{body}4/row/{trueRow}/cell/2", new("paragraph", "Edited by derived locator"))]));
        Check(Items(tools.ReadWord(edited, maxPageBytes: 220000))[3].GetProperty("rows")[trueRow - 1][1].GetString() == "Edited by derived locator", "edit_word changes the row a partial page's derived locator names");
        // Continuations stay bound to their arguments and revision.
        Error(tools.ReadWord(big, 4, 1, continuation: next, maxPageBytes: 3000), "invalid_cursor");
        Error(tools.ReadWord(big, 4, 1, continuation: next, maxPageBytes: 2000, format: "detailed"), "invalid_cursor");
        Error(tools.ReadWord(big, 4, 2, continuation: next, maxPageBytes: 2000), "invalid_cursor");
        Check(true, "a mid-table continuation is refused with changed maxPageBytes, format or count");
        string moving = Path.Combine(directory, "word-big-moving.docx");
        File.Copy(big, moving);
        string movingNext = Result(tools.ReadWord(moving, 4, 1, maxPageBytes: 2000)).GetProperty("result").GetProperty("pagination").Next()!;
        EditBody(moving, b => b.Elements(ReadingPackage.W + "p").Last().Add(new XElement(ReadingPackage.W + "r", new XElement(ReadingPackage.W + "t", " changed"))));
        Error(tools.ReadWord(moving, 4, 1, continuation: movingNext, maxPageBytes: 2000), "stale_revision");
        Check(true, "a mid-table continuation is refused after the file changed");

        // 4. One row above the budget goes out alone and whole; a table above the hard 220000-byte item limit pages instead of item_limit.
        string wide = Path.Combine(directory, "word-wide-row.docx");
        Result(await tools.CreateWord(wide, new([new("table", rows: [["small 1", "a"], ["huge", new string('w', 6000)], ["small 3", "c"], ["small 4", "d"]])])));
        var widePages = WordPages(tools, wide, maxPageBytes: 1024);
        var hugePage = widePages.Single(p => p.GetProperty("items")[0].GetProperty("rows").EnumerateArray().Any(r => r[0].GetString() == "huge"));
        Check(hugePage.GetProperty("items")[0].GetProperty("rows").GetArrayLength() == 1 && ItemsBytes(hugePage) > 1024
            && widePages.SelectMany(p => p.GetProperty("items")[0].GetProperty("rows").EnumerateArray()).Select(r => r[0].GetString()).SequenceEqual(["small 1", "huge", "small 3", "small 4"]),
            "a single row above the soft budget is sent whole on its own page");
        string giant = Path.Combine(directory, "word-giant-table.docx");
        Result(await tools.CreateWord(giant, new([new("table", rows: [.. Enumerable.Range(1, 300).Select(r => new[] { "G" + r, new string('g', 400), new string('h', 400) })])])));
        foreach (string format in new[] { "table", "detailed" })
        {
            var giantPages = WordPages(tools, giant, format: format);
            int giantRows = giantPages.Sum(p => p.GetProperty("items")[0].GetProperty("rows").GetArrayLength());
            Check(giantPages.Count > 5 && giantRows == 300 && giantPages.All(p => ItemsBytes(p) <= PageLimits.SoftPageBytes),
                $"{format}: a table block above the 220000-byte hard limit pages by rows within the default budget instead of returning item_limit");
        }
        string partial = secondPart.GetRawText();
        Console.WriteLine("MEASURE: partial table item (first 300 of " + partial.Length + " chars): " + partial[..300]);
    }
}

static class XElementExtensions
{
    internal static XElement Also(this XElement element, Action<XElement> action)
    {
        action(element);
        return element;
    }
}
