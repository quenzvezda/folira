using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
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
    public WordReader(string path)
    {
        // .docm has the same document parts; its VBA part is never read. A .doc path reaches the
        // reader only when its content is a .docx package (LegacyConversions.Attach).
        if (Path.GetExtension(path).ToLowerInvariant() is not (".docm" or ".doc")) Kind(path, ".docx");
        zip = Open(path);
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
                    relationshipId = link,
                    supported = false,
                    reason = "external/linked image; never fetched"
                };
            return new
            {
                locator,
                relationshipId = link,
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
                relationshipId = id,
                supported = false,
                reason = "missing image relationship"
            };
        if ((string?)rel.Attribute("TargetMode") == "External")
            return new
            {
                locator,
                relationshipId = id,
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
                relationshipId = id,
                part,
                supported = false,
                reason = "embedded image exceeds 8 MB extraction bound",
                bytes = entry.Length
            };
        using var stream = entry.Open();
        string hash = "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
        // A supported main-body image needs no note: read_word_image extracts it.
        if (supported && partName == "word/document.xml")
            return new { locator, relationshipId = id, part, supported, bytes = entry.Length, revision = hash };
        return new
        {
            locator,
            relationshipId = id,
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
            paragraph["text"] = ParagraphText(node);
            paragraph["images"] = images;
            paragraph["unsupported"] = (styleProblem is null ? unsupported : unsupported.Append(styleProblem)).ToArray();
            object result = IncludeRuns ? WithRuns(paragraph, node) : paragraph;
            return IncludeRevisions ? WithRevisions(result, node, locator) : result;
        }
        if (node.Name == W + "tbl")
        {
            int rows = 0, cells = 0;
            var table = node.Elements(W + "tr").Select((tr, ri) =>
            {
                if (++rows > 1000)
                    throw Unsupported("A Word table exceeds 1000 rows.");
                return new
                {
                    locator = locator + "/row/" + (ri + 1),
                    cells = tr.Elements(W + "tc").Select((tc, ci) =>
                {
                    if (++cells > 10000)
                        throw Unsupported("A Word table exceeds 10000 cells.");
                    string loc = locator + "/row/" + (ri + 1) + "/cell/" + (ci + 1);
                    var cell = new Dictionary<string, object?>
                    {
                        ["locator"] = loc,
                        ["gridSpan"] = (int?)tc.Element(W + "tcPr")?.Element(W + "gridSpan")?.Attribute(W + "val") ?? 1
                    };
                    if (tc.Element(W + "tcPr")?.Element(W + "vMerge") is { } merge) cell["verticalMerge"] = (string?)merge.Attribute(W + "val") ?? "continue";
                    cell["blocks"] = tc.Elements().Where(n => n.Name != W + "tcPr").Select((n, i) => Block(n, loc + "/block/" + (i + 1), depth + 1)).ToArray();
                    return cell;
                }).ToArray()
                };
            }).ToArray();
            return new
            {
                locator,
                type = "table",
                rows = table
            };
        }
        return new
        {
            locator,
            type = "unsupported",
            structure = node.Name.ToString(),
            reason = "main-body block outside paragraph/table scope; not silently treated as complete text"
        };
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
            yield return Block(node, "word/document.xml#body/block/" + i, 0);
        }
    }
    public (byte[] Bytes, string Mime, string Part) ExtractImage(string relationshipId)
    {
        if (relationshipId.Length > 128)
            throw new InputException("The image locator is not a valid image reference from read.");
        if (!document.Descendants(A + "blip").Any(e => (string?)e.Attribute(R + "embed") == relationshipId))
            throw Unsupported("Image relationship is not used by a supported main-document drawing.");
        var rel = rels.SingleOrDefault(r => (string?)r.Attribute("Id") == relationshipId) ?? throw new InvalidDataException("Image relationship missing");
        if (!((string?)rel.Attribute("Type") ?? "").EndsWith("/image", StringComparison.Ordinal))
            throw Unsupported("Relationship is not an image.");
        string part = Resolve("word/document.xml", rel);
        var entry = zip.GetEntry(part) ?? throw new InvalidDataException("Image missing");
        if (entry.Length > 8_000_000)
            throw new FoliraException("image_limit", "Embedded image exceeds 8 MB.", "Use a smaller supported embedded image.");
        using var ms = new MemoryStream();
        using (var stream = entry.Open())
            stream.CopyTo(ms);
        byte[] bytes = ms.ToArray();
        string ext = Path.GetExtension(part).ToLowerInvariant();
        bool png = bytes.Length >= 8 && bytes.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 });
        bool jpeg = bytes.Length >= 3 && bytes[0] == 255 && bytes[1] == 216 && bytes[2] == 255;
        if (ext == ".png" && png)
            return (bytes, "image/png", part);
        if (ext is ".jpg" or ".jpeg" && jpeg)
            return (bytes, "image/jpeg", part);
        throw Unsupported("Only signature-checked embedded PNG/JPEG extraction is supported; this is not image decoding or page rendering.");
    }
    public void Dispose() => zip.Dispose();
}
