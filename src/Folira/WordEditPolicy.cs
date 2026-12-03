using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Folira;

// Package policy for transforming an existing Word document, including documents saved
// by Microsoft Word. An edit rewrites only the parts it changes; every other part is
// carried through byte-for-byte, so content that is inert for the edit only has to be
// recognised, not interpreted. Parts that can execute, embed, bind or fetch content
// (macros, OLE/ActiveX, add-ins, attached templates, external relationships other than
// web hyperlinks) are still refused, as is any part this list does not name.
public static partial class PackageWriter
{
    const string PackageRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/";
    const string WordprocessingMl = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

    static readonly Regex WordPartNames = new(
        @"^(\[Content_Types\]\.xml|_rels/\.rels"
        + @"|docProps/(core|app|custom)\.xml|docProps/thumbnail\.(jpeg|jpg|png|emf|wmf)"
        + @"|word/(document|styles|stylesWithEffects|numbering|settings|fontTable|webSettings|footnotes|endnotes|comments|commentsExtended|commentsIds|commentsExtensible|people)\.xml"
        + @"|word/(header|footer)[0-9]+\.xml|word/theme/theme[0-9]+\.xml"
        + @"|word/_rels/(document|header[0-9]+|footer[0-9]+|footnotes|endnotes|comments)\.xml\.rels"
        + @"|word/media/[A-Za-z0-9_-]+\.(png|jpg|jpeg|gif|bmp|tif|tiff|emf|wmf|svg)"
        + @"|word/glossary/(document|styles|stylesWithEffects|numbering|settings|fontTable|webSettings)\.xml|word/glossary/_rels/document\.xml\.rels"
        + @"|customXml/item[0-9]+\.xml|customXml/itemProps[0-9]+\.xml|customXml/_rels/item[0-9]+\.xml\.rels)$",
        RegexOptions.CultureInvariant);

    static readonly HashSet<string> WordRelationshipTypes = new(StringComparer.Ordinal)
    {
        Relationship + "officeDocument", Relationship + "extended-properties",
        Relationship + "custom-properties", PackageRelationship + "core-properties", PackageRelationship + "thumbnail",
        Relationship + "styles", Relationship + "numbering", Relationship + "settings",
        Relationship + "fontTable", Relationship + "webSettings", Relationship + "theme",
        Relationship + "image", Relationship + "header", Relationship + "footer",
        Relationship + "footnotes", Relationship + "endnotes", Relationship + "comments",
        Relationship + "glossaryDocument", Relationship + "customXml", Relationship + "customXmlProps",
        "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects",
        "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
        "http://schemas.microsoft.com/office/2011/relationships/people",
        "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
        "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible",
    };

    static readonly HashSet<string> WordContentTypes = new(StringComparer.Ordinal)
    {
        "application/vnd.openxmlformats-package.relationships+xml", "application/xml",
        "application/vnd.openxmlformats-package.core-properties+xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        "application/vnd.openxmlformats-officedocument.custom-properties+xml", "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
        "application/vnd.openxmlformats-officedocument.theme+xml", "application/vnd.ms-word.stylesWithEffects+xml",
        WordprocessingMl + "document.main+xml", WordprocessingMl + "document.glossary+xml", WordprocessingMl + "styles+xml",
        WordprocessingMl + "numbering+xml", WordprocessingMl + "settings+xml", WordprocessingMl + "fontTable+xml",
        WordprocessingMl + "webSettings+xml", WordprocessingMl + "header+xml", WordprocessingMl + "footer+xml",
        WordprocessingMl + "footnotes+xml", WordprocessingMl + "endnotes+xml", WordprocessingMl + "comments+xml",
        WordprocessingMl + "commentsExtended+xml", WordprocessingMl + "commentsIds+xml", WordprocessingMl + "commentsExtensible+xml",
        WordprocessingMl + "people+xml",
        "image/png", "image/jpeg", "image/gif", "image/bmp", "image/tiff", "image/x-emf", "image/x-wmf", "image/svg+xml",
    };

    // Relationship parts whose owners may carry web hyperlinks.
    static readonly Regex WordHyperlinkOwners = new(@"^word/_rels/(document|header[0-9]+|footer[0-9]+|footnotes|endnotes|comments)\.xml\.rels$", RegexOptions.CultureInvariant);

    static string RelationshipOwner(string relationshipsPart)
        => relationshipsPart == "_rels/.rels" ? "" : relationshipsPart.Replace("/_rels/", "/")[..^5];

    /// <summary>
    /// The one external relationship class Word editing and Word previews accept: an
    /// external hyperlink relationship to an absolute http/https/mailto target, owned by
    /// the main document, a header/footer, notes or comments, and referenced only as
    /// the r:id of w:hyperlink elements. Hyperlinks are navigational; nothing fetches them.
    /// </summary>
    internal static bool IsWordWebHyperlink(string relationshipsPart, XElement relationship, XDocument? owner)
    {
        if (!WordHyperlinkOwners.IsMatch(relationshipsPart) || relationship.Name != P + "Relationship"
            || (string?)relationship.Attribute("Type") != Relationship + "hyperlink"
            || (string?)relationship.Attribute("TargetMode") != "External"
            || !IsAllowedHyperlink((string?)relationship.Attribute("Target")))
            return false;
        string? id = (string?)relationship.Attribute("Id");
        if (id is null || owner is null)
            return false;
        // Any other element pointing at the relationship (a picture source, an OLE link)
        // would make Word load the target rather than navigate to it.
        return owner.Descendants().Attributes().Where(a => a.Name.Namespace == R && a.Value == id)
            .All(a => a.Name == R + "id" && a.Parent!.Name == W + "hyperlink");
    }

    /// <summary>Preview pre-check form of <see cref="IsWordWebHyperlink"/> over an open package.</summary>
    internal static bool IsWordWebHyperlink(ZipArchive zip, string relationshipsPart, XElement relationship)
    {
        string owner = RelationshipOwner(relationshipsPart);
        return zip.GetEntry(owner) is not null && IsWordWebHyperlink(relationshipsPart, relationship, ReadingPackage.Load(zip, owner));
    }

    static Dictionary<string, byte[]> WordPackage(string? source)
    {
        if (source is null)
            return [];
        using var zip = ReadingPackage.Open(source);
        var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        long aggregate = 0;
        foreach (var entry in zip.Entries)
        {
            if (entry.Length > 16_000_000 || (aggregate += entry.Length) > 64_000_000)
                Refuse("Editing is limited to 64 MB expanded packages and 16 MB per part.");
            if (!WordPartNames.IsMatch(entry.FullName))
                Refuse("Unsupported package part: " + entry.FullName + " (macros, embedded objects, ActiveX, charts, add-ins and other unlisted parts are not edited).");
            using var input = entry.Open();
            using var output = new MemoryStream();
            input.CopyTo(output);
            result.Add(entry.FullName, output.ToArray());
        }
        foreach (var (name, bytes) in result.Where(p => p.Key.EndsWith(".rels", StringComparison.Ordinal)))
        {
            var xml = Xml(bytes);
            if (xml.Root?.Name != P + "Relationships")
                Refuse("Unsupported relationships namespace.");
            string owner = RelationshipOwner(name);
            XDocument? ownerXml = null;
            foreach (var rel in xml.Root!.Elements())
            {
                if (rel.Name != P + "Relationship")
                    Refuse("Unknown relationship markup.");
                if ((string?)rel.Attribute("TargetMode") == "External")
                {
                    ownerXml ??= result.TryGetValue(owner, out var ownerBytes) ? Xml(ownerBytes) : null;
                    if (IsWordWebHyperlink(name, rel, ownerXml))
                        continue;
                    Refuse("External relationships other than http/https/mailto hyperlinks referenced by w:hyperlink are outside the editing subset (attached templates, linked images, data sources and similar are never followed).");
                }
                string type = (string?)rel.Attribute("Type") ?? "";
                if (!WordRelationshipTypes.Contains(type))
                    Refuse("Unsupported relationship type: " + type);
                if (!result.ContainsKey(ReadingPackage.Resolve(owner, rel)))
                    Refuse("Relationship refers to an absent or unsupported part.");
            }
        }
        var types = Get(result, "[Content_Types].xml");
        if (types.Root?.Name != C + "Types")
            Refuse("Unsupported content-types namespace.");
        const string main = "word/document.xml";
        if (types.Root!.Elements(C + "Override").Count(t => (string?)t.Attribute("PartName") == "/" + main && (string?)t.Attribute("ContentType") == WordprocessingMl + "document.main+xml") != 1)
            Refuse("Missing or unsupported main content type (macro-enabled and template documents are not edited).");
        if (Get(result, "_rels/.rels").Root!.Elements().Count(r => (string?)r.Attribute("Type") == Relationship + "officeDocument" && ReadingPackage.Resolve("", r) == main) != 1)
            Refuse("Missing or ambiguous main document relationship.");
        foreach (var type in types.Root.Elements())
        {
            if (type.Name != C + "Default" && type.Name != C + "Override" || !WordContentTypes.Contains((string?)type.Attribute("ContentType") ?? ""))
                Refuse("Unsupported content type (including macro-enabled/custom content).");
            if (type.Name == C + "Override" && !result.ContainsKey(((string?)type.Attribute("PartName") ?? "").TrimStart('/')))
                Refuse("Content type references an absent part.");
        }
        return result;
    }

    /// <summary>Document-wide refusals that do not depend on which blocks an edit targets.</summary>
    static void ValidateWordDocument(Dictionary<string, byte[]> parts, XDocument document, XDocument rels)
    {
        if (document.Root?.Name != W + "document" || document.Root.Element(W + "body") is null)
            Refuse("Word namespace/root is outside the supported transitional OpenXML subset.");
        if (parts.TryGetValue("word/settings.xml", out var settingsBytes))
        {
            var settings = Xml(settingsBytes);
            if (settings.Descendants().Any(e => e.Name == W + "documentProtection" || e.Name == W + "writeProtection"))
                Refuse("Word document/editing protection is outside targeted editing support; protection is not removed or bypassed.");
            if (settings.Root?.Element(W + "trackRevisions") is { } track && (string?)track.Attribute(W + "val") is not ("0" or "false" or "off"))
                Refuse("Track Changes is on in this document; Folira edits would not be recorded as tracked revisions. Turn tracking off in Word first.");
        }
        foreach (var link in document.Descendants(W + "hyperlink").Where(l => l.Attribute(R + "id") is not null))
        {
            string id = (string)link.Attribute(R + "id")!;
            if (!rels.Root!.Elements().Any(r => (string?)r.Attribute("Id") == id && IsWordWebHyperlink("word/_rels/document.xml.rels", r, document)))
                Refuse("Hyperlinks require a supported external http/https/mailto relationship.");
        }
    }

    /// <summary>Inserts before the first child named in <paramref name="followers"/>, else appends (schema child order).</summary>
    static void InsertInOrder(XElement parent, XElement element, params string[] followers)
    {
        var next = parent.Elements().FirstOrDefault(e => e.Name.Namespace == W && followers.Contains(e.Name.LocalName));
        if (next is null)
            parent.Add(element);
        else
            next.AddBeforeSelf(element);
    }

    /// <summary>Saves edited Word XML without re-indenting, so untouched nodes stay node-for-node equal.</summary>
    static void PutExact(Dictionary<string, byte[]> parts, string name, XDocument xml)
    {
        using var stream = new MemoryStream();
        xml.Save(stream, SaveOptions.DisableFormatting);
        parts[name] = stream.ToArray();
    }

    /// <summary>Smallest content width/height (twips) over every section of the document.</summary>
    static (int Width, int Height) ContentArea(XElement body, double? marginInches)
    {
        int width = int.MaxValue, height = int.MaxValue;
        var sections = body.Descendants(W + "sectPr").ToList();
        foreach (var section in sections.Count == 0 ? [new XElement(W + "sectPr")] : sections)
        {
            int? Margin(string side) => marginInches is null ? (int?)section.Element(W + "pgMar")?.Attribute(W + side) ?? 1440 : (int)Math.Round(marginInches.Value * 1440);
            width = Math.Min(width, ((int?)section.Element(W + "pgSz")?.Attribute(W + "w") ?? 11906) - Margin("left")!.Value - Margin("right")!.Value);
            height = Math.Min(height, ((int?)section.Element(W + "pgSz")?.Attribute(W + "h") ?? 16838) - Margin("top")!.Value - Margin("bottom")!.Value);
        }
        return (width, height);
    }
}
