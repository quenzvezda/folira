using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Serialization;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

public sealed partial class WordReader : IDisposable
{
    readonly ZipArchive zip;
    readonly XDocument document;
    readonly List<XElement> rels;
    // Part whose relationships resolve images/hyperlinks for the blocks being read.
    // Main-body reads use word/document.xml; reads of other parts switch per part.
    string partName = "word/document.xml";
    List<XElement> partRels;
    /// <summary>Adds a merged inline run list to paragraph/heading blocks.</summary>
    public bool IncludeRuns { get; init; }
    /// <summary>
    /// The lean read format (format table, the default): empty lists omitted, table rows as
    /// arrays of cells without row/cell/paragraph locators (see LeanCell).
    /// </summary>
    public bool Lean { get; init; }
    /// <summary>Omits empty images/unsupported lists while keeping the detailed shape (compare).</summary>
    public bool OmitEmptyLists { get; init; }
    public WordReader(string path) : this(OpenDocument(path), "") { }
    static ZipArchive OpenDocument(string path)
    {
        // .docm has the same document parts; its VBA part is never read. A .doc path reaches the
        // reader only when its content is a .docx package (LegacyConversions.Attach).
        if (Path.GetExtension(path).ToLowerInvariant() is not (".docm" or ".doc")) Kind(path, ".docx");
        return Open(path);
    }
    // Owns the package. idPrefix marks the relationship ids of an imported part (WordImports.cs).
    WordReader(ZipArchive package, string idPrefix)
    {
        zip = package;
        this.idPrefix = idPrefix;
        try
        {
            document = Load(zip, "word/document.xml");
            if (document.Root?.Name != W + "document") throw Unsupported("Word namespace/root is outside the supported transitional OpenXML subset.");
            rels = Relationships(zip, "word/document.xml");
            partRels = rels;
            if (zip.GetEntry("word/styles.xml") is not null)
                LoadStyles(Load(zip, "word/styles.xml"));
        }
        catch { zip.Dispose(); throw; }
    }
    string ParagraphText(XElement e)
    {
        var result = new StringBuilder();
        foreach (var n in e.Descendants())
            // Deleted or moved-away revision text and mc:Fallback duplicates of mc:Choice content are not text.
            if (!n.Ancestors(W + "del").Any() && !n.Ancestors(W + "moveFrom").Any() && !n.Ancestors(WordMarkup.Mc + "Fallback").Any())
            {
                // Tab stops in pPr/tabs are layout definitions, not tab characters.
                bool inRun = n.Parent?.Name == W + "r";
                if (n.Name == W + "t")
                    result.Append(n.Value);
                else if (n.Name == W + "tab" && inRun)
                    result.Append('\t');
                else if ((n.Name == W + "br" || n.Name == W + "cr") && inRun)
                    result.Append(WordMarkup.BreakText(n));
                if (result.Length > 64000)
                    throw Unsupported("Selected paragraph text exceeds 64000 characters.");
            }
        string text = result.ToString();
        TextBound(text);
        return text;
    }
    object Image(XElement blip, string locator)
    {
        string? id = (string?)blip.Attribute(R + "embed"), link = (string?)blip.Attribute(R + "link");
        if (id is null)
        {
            // The linked target is reported (shortened), never fetched.
            string? target = link is null ? null : (string?)partRels.FirstOrDefault(r => (string?)r.Attribute("Id") == link)?.Attribute("Target");
            if (target is null)
                return new
                {
                    locator,
                    relationshipId = link is null ? null : idPrefix + link,
                    supported = false,
                    reason = "external/linked image; never fetched"
                };
            return new
            {
                locator,
                relationshipId = idPrefix + link,
                supported = false,
                reason = "external/linked image; never fetched",
                target = target.Length > 240 ? target[..240] + "..." : target
            };
        }
        var rel = partRels.SingleOrDefault(r => (string?)r.Attribute("Id") == id);
        if (rel is null)
            return new
            {
                locator,
                relationshipId = idPrefix + id,
                supported = false,
                reason = "missing image relationship"
            };
        if ((string?)rel.Attribute("TargetMode") == "External")
            return new
            {
                locator,
                relationshipId = idPrefix + id,
                supported = false,
                reason = "external relationship; never fetched"
            };
        string part = Resolve(partName, rel);
        var entry = zip.GetEntry(part) ?? throw new InvalidDataException("Image part missing");
        bool supported = ((string?)rel.Attribute("Type"))?.EndsWith("/image", StringComparison.Ordinal) == true && Path.GetExtension(part).ToLowerInvariant() is ".png" or ".jpg" or ".jpeg";
        if (entry.Length > 8_000_000)
            return new
            {
                locator,
                relationshipId = idPrefix + id,
                part,
                supported = false,
                reason = "embedded image exceeds 8 MB extraction bound",
                bytes = entry.Length
            };
        using var stream = entry.Open();
        string hash = "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
        // A supported main-body image needs no note: read_word_image extracts it.
        if (supported && partName == "word/document.xml")
            return new { locator, relationshipId = idPrefix + id, part, supported, bytes = entry.Length, revision = hash };
        return new
        {
            locator,
            relationshipId = idPrefix + id,
            part,
            supported,
            bytes = entry.Length,
            revision = hash,
            semantics = !supported ? "unsupported embedded image format; metadata only"
                : "embedded original in a related part; metadata only (read_word_image extracts main-body images)"
        };
    }
    object Block(XElement node, string locator, int depth)
    {
        if (depth > 8)
            throw Unsupported("Nested Word table depth exceeds 8.");
        if (node.Name == W + "p")
        {
            string? style = (string?)node.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val");
            var (outline, styleProblem) = Outline(node);
            if (node.Descendants(A + "blip").Take(33).Count() > 32)
                throw Unsupported("One paragraph has more than 32 drawing images.");
            var images = node.Descendants(A + "blip").Select((e, i) => Image(e, locator + "/image/" + (i + 1))).ToArray();
            var unsupported = node.Descendants().Where(e => e.Name.LocalName is "object" or "pict" or "fldChar" or "instrText" or "del" or "ins" or "smartTag" or "txbxContent" or "sdt").Select(e => e.Name.LocalName).Distinct();
            // headingLevel and styleId are omitted when the paragraph has none.
            var paragraph = new Dictionary<string, object?>
            {
                ["locator"] = locator,
                ["type"] = outline is not null ? "heading" : "paragraph"
            };
            if (outline is not null) paragraph["headingLevel"] = outline + 1;
            if (style is not null) paragraph["styleId"] = style;
            // compare ignores numbering: one inserted item would change every later label.
            if (!OmitEmptyLists && ListItem(node) is { } list) paragraph["list"] = list;
            paragraph["text"] = ParagraphText(node);
            var problems = (styleProblem is null ? unsupported : unsupported.Append(styleProblem)).ToArray();
            // The lean format (and compare) state only what is true for this paragraph.
            bool omitEmpty = Lean || OmitEmptyLists;
            if (images.Length > 0 || !omitEmpty) paragraph["images"] = images;
            if (problems.Length > 0 || !omitEmpty) paragraph["unsupported"] = problems;
            // Struck-through text reads like any other, so the paragraph says which text it is.
            if (!OmitEmptyLists && Struck(node) is { Length: > 0 } struck) paragraph["struck"] = struck;
            if (IncludeRuns) paragraph["runs"] = Runs(node);
            if (IncludeRevisions) WithRevisions(paragraph, node, locator);
            return paragraph;
        }
        if (node.Name == W + "tbl")
        {
            int rows = 0, cells = 0;
            var table = node.Elements(W + "tr").Select((tr, ri) =>
            {
                if (++rows > 1000)
                    throw Unsupported("A Word table exceeds 1000 rows.");
                var row = tr.Elements(W + "tc").Select((tc, ci) =>
                {
                    if (++cells > 10000)
                        throw Unsupported("A Word table exceeds 10000 cells.");
                    string loc = locator + "/row/" + (ri + 1) + "/cell/" + (ci + 1);
                    int span = (int?)tc.Element(W + "tcPr")?.Element(W + "gridSpan")?.Attribute(W + "val") ?? 1;
                    string? merge = tc.Element(W + "tcPr")?.Element(W + "vMerge") is { } vMerge ? (string?)vMerge.Attribute(W + "val") ?? "continue" : null;
                    var blocks = tc.Elements().Where(n => n.Name != W + "tcPr").Select((n, i) => Block(n, loc + "/block/" + (i + 1), depth + 1));
                    if (Lean)
                        return LeanCell(span, merge, blocks.Select(LeanInCell).ToArray());
                    var cell = new Dictionary<string, object?>
                    {
                        ["locator"] = loc,
                        ["gridSpan"] = span
                    };
                    if (merge is not null) cell["verticalMerge"] = merge;
                    cell["blocks"] = blocks.ToArray();
                    return cell;
                }).ToArray();
                return Lean ? row : (object)new { locator = locator + "/row/" + (ri + 1), cells = row };
            }).ToArray<object>();
            return new TableBlock { Locator = locator, Rows = table };
        }
        return new Dictionary<string, object?>
        {
            ["locator"] = locator,
            ["type"] = "unsupported",
            ["structure"] = node.Name.ToString(),
            ["reason"] = "main-body block outside paragraph/table scope; not silently treated as complete text"
        };
    }
    // Lean table cells (format table). Row r and cell c of a table block are positions in its
    // rows array and in that row (plus firstRow - 1 on a partial page), exactly the indexes of
    // the detailed locators <table>/row/r/cell/c, and block k of a cell is <cell>/block/k. A cell
    // holding one plain paragraph and no merge is its text; any other cell is an object with
    // gridSpan (when not 1), verticalMerge, and text (one plain paragraph) or blocks (its blocks
    // in order, a plain paragraph as its text, others as lean blocks without locator).
    static object LeanCell(int span, string? merge, object[] blocks)
    {
        bool single = blocks.Length == 1 && blocks[0] is string;
        if (span == 1 && merge is null && single)
            return blocks[0];
        var cell = new Dictionary<string, object?>();
        if (span != 1) cell["gridSpan"] = span;
        if (merge is not null) cell["verticalMerge"] = merge;
        if (single) cell["text"] = blocks[0];
        else cell["blocks"] = blocks;
        return cell;
    }
    // The text of a paragraph with nothing else to say: no heading level, numbering, image, marker,
    // runs or revisions. Its style is formatting, which format detailed shows.
    static string? PlainText(object block)
        => block is Dictionary<string, object?> item && item.GetValueOrDefault("type") is "paragraph" && item.Keys.All(k => k is "locator" or "type" or "styleId" or "text") ? item["text"] as string : null;
    // A block inside a lean cell: its locator is derived, a plain paragraph is just its text.
    static object LeanInCell(object block)
    {
        if (block is TableBlock table)
            return table with { Locator = null };
        var item = (Dictionary<string, object?>)block;
        if (PlainText(item) is { } text)
            return text;
        return item.Where(p => p.Key != "locator").ToDictionary(p => p.Key, p => p.Value);
    }
    // A top-level paragraph with nothing to read: no text other than spaces and tabs, no image,
    // field, revision or other marker, and not a heading. Page and column breaks count as content.
    bool EmptyParagraph(XElement node)
        => node.Name == W + "p" && !node.Descendants().Any(e => e.Name.LocalName is "blip" or "drawing" or "object" or "pict" or "fldChar" or "instrText" or "fldSimple" or "del" or "ins" or "smartTag" or "txbxContent" or "sdt")
            && ParagraphText(node).All(c => c is ' ' or '\u00A0' or '\t') && Outline(node) is (null, null);

    public IEnumerable<object> Blocks(int start, int count, CancellationToken ct, bool skipEmpty = false)
    {
        if (start < 1 || count is < 1 or > 1000 || start > 1000000)
            throw new InputException("A Word selection covers 1..1000 blocks.");
        var body = document.Root?.Element(W + "body") ?? throw new InvalidDataException("Word body missing");
        int i = 0;
        foreach (var node in body.Elements().Where(n => n.Name != W + "sectPr"))
        {
            ct.ThrowIfCancellationRequested();
            i++;
            if (i < start)
                continue;
            if (i >= (long)start + count)
                yield break;
            if (skipEmpty && EmptyParagraph(node))
                continue;
            if (IsImport(node))
            {
                foreach (var imported in ImportedBlocks(node, i, skipEmpty, ct))
                    yield return imported;
                continue;
            }
            yield return Block(node, "word/document.xml#body/block/" + i, 0);
        }
    }
    public (byte[] Bytes, string Mime, string Part) ExtractImage(string relationshipId)
    {
        if (relationshipId.Length > 128)
            throw new InputException("The image locator is not a valid image reference from read.");
        if (ImportedImageId.Match(relationshipId) is { Success: true } imported)
        {
            int block = int.Parse(imported.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
            if (Imports().FirstOrDefault(i => i.Block == block).Content?.Reader is { } reader)
                return reader.ExtractImage(imported.Groups[2].Value);
        }
        if (!document.Descendants(A + "blip").Any(e => (string?)e.Attribute(R + "embed") == relationshipId))
            throw Unsupported("Image relationship is not used by a supported main-document drawing.");
        var rel = rels.SingleOrDefault(r => (string?)r.Attribute("Id") == relationshipId) ?? throw new InvalidDataException("Image relationship missing");
        if (!((string?)rel.Attribute("Type") ?? "").EndsWith("/image", StringComparison.Ordinal))
            throw Unsupported("Relationship is not an image.");
        string part = Resolve("word/document.xml", rel);
        var (bytes, mime) = EmbeddedImages.Read(zip, part);
        return (bytes, mime, part);
    }
    public void Dispose()
    {
        DisposeImports();
        zip.Dispose();
    }
}

// A Word table block in either read format: rows are detailed row objects or lean cell arrays.
// A page splits a top-level table between whole rows (ReadPagination.Page); the part carries
// firstRow (1-based index of rows[0] in the block, omitted for 1) and rowCount (all rows of the
// block), and only a part has rowCount. Nested tables leave out their derived locator.
public sealed record TableBlock : IRowSplittable
{
    [JsonPropertyName("locator"), JsonPropertyOrder(0), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? Locator { get; init; }
    [JsonPropertyName("type"), JsonPropertyOrder(1)]
    public string Type => "table";
    [JsonPropertyName("firstRow"), JsonPropertyOrder(2), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? FirstRow { get; init; }
    [JsonPropertyName("rowCount"), JsonPropertyOrder(3), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? RowCount { get; init; }
    [JsonPropertyName("rows"), JsonPropertyOrder(4)]
    public required IReadOnlyList<object> Rows { get; init; }
    IReadOnlyList<object> IRowSplittable.SplitRows => Rows;
    object IRowSplittable.Slice(int first, int count)
        => this with { FirstRow = first > 0 ? first + 1 : null, RowCount = Rows.Count, Rows = Rows.Skip(first).Take(count).ToArray() };
}
