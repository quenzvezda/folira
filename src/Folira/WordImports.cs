using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Imported content (w:altChunk): a whole HTML page or Word document stored as a part of the
// package, which Word merges into the body only when it opens the file. Web applications that
// "export to Word" often write a body that is nothing but one such part. HTML is converted by
// the static reader used for HTML files, a Word document is read as it is; both are read by a
// nested WordReader, so styles, numbering and images are those of the imported part.
//
// The altChunk stays one body block, so the numbers of the blocks around it do not change. Its
// content follows it with locators <block>/chunk/K, which are no edit locators; the edit tools
// refuse a document with such a part. Relationship ids of its images start with chunkN: (N = the body block).
public sealed partial class WordReader
{
    internal const string ImportSegment = "/chunk/";
    const long MaxImportedPartBytes = 32_000_000, MaxImportedBytes = 64_000_000;

    sealed record ImportedContent(string? Part, string? Format, WordReader? Reader, string? Problem);

    readonly Dictionary<XElement, ImportedContent> imports = [];
    // "chunkN:" in the reader of an imported part, else empty.
    readonly string idPrefix;
    long importedBytes;

    static readonly Regex ImportedImageId = new("^chunk([1-9][0-9]{0,6}):(.+)$", RegexOptions.CultureInvariant);

    static bool IsImport(XElement node) => node.Name == W + "altChunk";

    // The content of a top-level altChunk, or why it is not read. block is its body block number.
    ImportedContent Imported(XElement node, int block, CancellationToken ct)
    {
        if (imports.TryGetValue(node, out var known))
            return known;
        string? part = null;
        ImportedContent Problem(string reason) => new(part, null, null, reason);
        ImportedContent Load()
        {
            if (idPrefix.Length > 0) return Problem("it is inside other imported content");
            string? id = (string?)node.Attribute(R + "id");
            var rel = rels.FirstOrDefault(r => (string?)r.Attribute("Id") == id);
            if (id is null || rel is null) return Problem("its relationship is missing");
            if ((string?)rel.Attribute("TargetMode") == "External") return Problem("it is outside the file; never fetched");
            part = TryResolve(rel);
            if (part is null || zip.GetEntry(part) is not { } entry) return Problem("its part is missing");
            if (entry.Length > MaxImportedPartBytes || (importedBytes += entry.Length) > MaxImportedBytes)
                return Problem("it exceeds the limit of 32 MB per part and 64 MB per document");
            var content = new MemoryStream();
            using (var stream = entry.Open()) stream.CopyTo(content);
            content.Position = 0;
            var head = content.GetBuffer().AsSpan(0, (int)Math.Min(content.Length, ContentSniff.HeadBytes));
            string start = Encoding.Latin1.GetString(head[..Math.Min(head.Length, 64)]).TrimStart();
            if (start.StartsWith("{\\rtf", StringComparison.Ordinal)) return Problem("RTF content is not supported");
            if (start.StartsWith("MIME-Version:", StringComparison.OrdinalIgnoreCase)) return Problem("MHTML content is not supported");
            bool htmlName = Path.GetExtension(part).ToLowerInvariant() is ".htm" or ".html" or ".xhtml" or ".xht";
            switch (ContentSniff.Of(head, htmlName))
            {
                case ContentKind.Html:
                    var converted = new MemoryStream();
                    HtmlConversion.Convert(content, converted, ct);
                    return new(part, "html", Nested(converted, block), null);
                case ContentKind.Zip:
                    return new(part, "docx", Nested(content, block), null);
                default:
                    return Problem("its content is neither HTML nor a Word document");
            }
        }
        try { known = Load(); }
        catch (Exception e) when (e is FoliraException or InvalidDataException or XmlException)
        {
            known = Problem(e is FoliraException ? e.Message : "its content is damaged or exceeds reader limits");
        }
        return imports[node] = known;
    }

    WordReader Nested(MemoryStream package, int block)
    {
        package.Position = 0;
        return new WordReader(Bounded(new ZipArchive(package, ZipArchiveMode.Read)), "chunk" + block + ":")
        {
            IncludeRuns = IncludeRuns,
            IncludeRevisions = IncludeRevisions,
            Lean = Lean,
            OmitEmptyLists = OmitEmptyLists
        };
    }

    // read: the altChunk block itself, then its content.
    IEnumerable<object> ImportedBlocks(XElement node, int block, bool skipEmpty, CancellationToken ct)
    {
        string locator = BodyPrefix + block;
        var import = Imported(node, block, ct);
        if (import.Reader is not { } reader)
        {
            var refused = new Dictionary<string, object?>
            {
                ["locator"] = locator,
                ["type"] = "unsupported",
                ["structure"] = node.Name.ToString()
            };
            if (import.Part is not null) refused["part"] = import.Part;
            refused["reason"] = "imported content (altChunk) not read: " + import.Problem + ". Word shows it; a .docx saved by Word holds it as ordinary blocks.";
            yield return refused;
            yield break;
        }
        yield return new Dictionary<string, object?>
        {
            ["locator"] = locator,
            ["type"] = "importedContent",
            ["part"] = import.Part,
            ["format"] = import.Format,
            ["blocks"] = reader.BodyElements().Count()
        };
        int index = 0;
        foreach (var child in reader.BodyElements())
        {
            ct.ThrowIfCancellationRequested();
            index++;
            if (skipEmpty && reader.EmptyParagraph(child))
                continue;
            yield return reader.Block(child, locator + ImportSegment + index, 0);
        }
    }

    // The readable imports of the body in document order, with their body block numbers.
    IEnumerable<(XElement Node, int Block, ImportedContent Content)> Imports(CancellationToken ct = default)
    {
        int block = 0;
        foreach (var node in BodyElements())
        {
            block++;
            if (IsImport(node) && Imported(node, block, ct) is { Reader: not null } content)
                yield return (node, block, content);
        }
    }

    // Related parts already read with the body are not listed as unread by part=related.
    bool ReadWithBody(string relationshipId) => Imports().Any(i => (string?)i.Node.Attribute(R + "id") == relationshipId);

    void DisposeImports()
    {
        foreach (var import in imports.Values) import.Reader?.Dispose();
    }
}
