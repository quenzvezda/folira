using System.ComponentModel;
using System.Xml;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using static Folira.ReadingPackage;

namespace Folira;

// Read-only extraction of content outside the main body: headers, footers, footnotes,
// endnotes and comments. Items are kept separate from main-body blocks and their
// locators are not editable. Other related parts are reported, never silently dropped.
public sealed partial class WordReader
{
    internal static readonly string[] PartKinds = ["header", "footer", "footnote", "endnote", "comment", "unsupported"]; // also listed in the kinds description
    internal const int MaxBlocksPerPartItem = 1000;
    // Relationship kinds that carry no reader-visible text or are covered elsewhere.
    static readonly HashSet<string> BenignRelationships = new(StringComparer.Ordinal)
    {
        "styles", "stylesWithEffects", "settings", "webSettings", "fontTable", "theme", "numbering", "image", "hyperlink", "customXml"
    };
    static readonly HashSet<string> CommentMetadata = new(StringComparer.Ordinal)
    {
        "commentsExtended", "commentsIds", "commentsExtensible", "people"
    };
    static readonly HashSet<string> NoteSeparators = new(StringComparer.Ordinal)
    {
        "separator", "continuationSeparator", "continuationNotice"
    };

    sealed record RelatedPart(string Kind, string RelationshipId, string RelationshipType, string? Part, XElement? Root, List<XElement> Rels, string? Problem);

    List<RelatedPart>? relatedParts;

    List<RelatedPart> RelatedParts()
    {
        if (relatedParts is not null)
            return relatedParts;
        var result = new List<RelatedPart>();
        foreach (var rel in rels)
        {
            string type = (string?)rel.Attribute("Type") ?? "";
            string name = type[(type.LastIndexOf('/') + 1)..];
            string id = (string?)rel.Attribute("Id") ?? "";
            if (BenignRelationships.Contains(name))
                continue;
            string? kind = name switch
            {
                "header" => "header",
                "footer" => "footer",
                "footnotes" => "footnote",
                "endnotes" => "endnote",
                "comments" => "comment",
                _ => null
            };
            if (kind is null)
            {
                string reason = CommentMetadata.Contains(name)
                    ? "comment reply/resolved/person metadata not interpreted; comments are listed flat"
                    : "related part not interpreted by read";
                result.Add(new("unsupported", id, type, TryResolve(rel), null, [], reason));
                continue;
            }
            result.Add(LoadRelated(kind, id, type, rel));
        }
        // Stable order: headers, footers, footnotes, endnotes, comments, then unsupported.
        return relatedParts = result.OrderBy(p => Array.IndexOf(PartKinds, p.Problem is null ? p.Kind : "unsupported")).ToList();
    }

    static string? TryResolve(XElement rel)
    {
        try
        {
            return (string?)rel.Attribute("TargetMode") == "External" ? null : Resolve("word/document.xml", rel);
        }
        catch (FoliraException)
        {
            return null;
        }
    }

    RelatedPart LoadRelated(string kind, string id, string type, XElement rel)
    {
        if ((string?)rel.Attribute("TargetMode") == "External")
            return new(kind, id, type, null, null, [], "external relationship; never fetched");
        string? part = TryResolve(rel);
        if (part is null)
            return new(kind, id, type, null, null, [], "relationship target outside the reader subset");
        if (zip.GetEntry(part) is null)
            return new(kind, id, type, part, null, [], "relationship target part is missing");
        try
        {
            var root = Load(zip, part).Root;
            string expected = kind switch
            {
                "header" => "hdr",
                "footer" => "ftr",
                "footnote" => "footnotes",
                "endnote" => "endnotes",
                _ => "comments"
            };
            if (root?.Name != W + expected)
                return new(kind, id, type, part, null, [], "part root is outside the supported transitional WordprocessingML subset");
            return new(kind, id, type, part, root, Relationships(zip, part), null);
        }
        catch (Exception e) when (e is FoliraException or InvalidDataException or XmlException)
        {
            return new(kind, id, type, part, null, [], e is FoliraException f ? f.Message : "part is not well-formed or exceeds reader limits");
        }
    }

    /// <summary>Notes/comments inside a loaded part, excluding layout separators.</summary>
    static IEnumerable<XElement> Entries(RelatedPart part) => part.Kind switch
    {
        "footnote" => part.Root!.Elements(W + "footnote").Where(n => !NoteSeparators.Contains((string?)n.Attribute(W + "type") ?? "")),
        "endnote" => part.Root!.Elements(W + "endnote").Where(n => !NoteSeparators.Contains((string?)n.Attribute(W + "type") ?? "")),
        "comment" => part.Root!.Elements(W + "comment"),
        _ => []
    };

    static string EntryPrefix(RelatedPart part, XElement entry)
        => $"{part.Part}#{part.Kind}/{(string?)entry.Attribute(W + "id")}/block/";

    /// <summary>Block containers of related parts, used by search scope=all.</summary>
    IEnumerable<(string Prefix, string Area, IEnumerable<XElement> Nodes)> PartContainers()
    {
        foreach (var part in RelatedParts().Where(p => p.Root is not null))
        {
            if (part.Kind is "header" or "footer")
                yield return (part.Part + "#block/", part.Kind, part.Root!.Elements());
            else
                foreach (var entry in Entries(part))
                    yield return (EntryPrefix(part, entry), part.Kind, entry.Elements());
        }
    }

    /// <summary>Header/footer relationship id to the sections (1-based, document order) referencing it.</summary>
    Dictionary<string, List<object>> SectionReferences()
    {
        var result = new Dictionary<string, List<object>>(StringComparer.Ordinal);
        int section = 0;
        foreach (var properties in document.Descendants(W + "sectPr"))
        {
            section++;
            foreach (var reference in properties.Elements().Where(e => e.Name == W + "headerReference" || e.Name == W + "footerReference"))
            {
                string id = (string?)reference.Attribute(R + "id") ?? "";
                if (!result.TryGetValue(id, out var list))
                    result[id] = list = [];
                list.Add(new
                {
                    section,
                    type = (string?)reference.Attribute(W + "type") ?? "default"
                });
            }
        }
        return result;
    }

    /// <summary>
    /// Main-body locators containing note references and comment ranges. The anchor is the
    /// innermost read block (table-cell blocks included) holding the marker.
    /// </summary>
    Dictionary<(string Kind, string Id), List<string>> Anchors(CancellationToken ct)
    {
        var result = new Dictionary<(string, string), List<string>>();
        foreach (var (locator, node) in Walk(BodyElements(), BodyPrefix))
        {
            ct.ThrowIfCancellationRequested();
            if (node.Name == W + "tbl")
                continue;
            foreach (var marker in node.DescendantsAndSelf())
            {
                string? kind = marker.Name.LocalName switch
                {
                    "footnoteReference" => "footnote",
                    "endnoteReference" => "endnote",
                    "commentRangeStart" or "commentRangeEnd" or "commentReference" => "comment",
                    _ => null
                };
                if (kind is null || marker.Name.Namespace != W)
                    continue;
                var key = (kind, (string?)marker.Attribute(W + "id") ?? "");
                if (!result.TryGetValue(key, out var list))
                    result[key] = list = [];
                if (!list.Contains(locator))
                    list.Add(locator);
            }
        }
        return result;
    }

    object[] PartBlocks(RelatedPart part, IEnumerable<XElement> nodes, string prefix)
    {
        if (nodes.Take(MaxBlocksPerPartItem + 1).Count() > MaxBlocksPerPartItem)
            throw Unsupported("One header, footer, note or comment has more than 1000 blocks.");
        // Images and hyperlinks resolve through the related part's own relationships.
        (partName, partRels) = (part.Part!, part.Rels);
        try
        {
            return nodes.Select((n, i) => Block(n, prefix + (i + 1), 0)).ToArray();
        }
        finally
        {
            (partName, partRels) = ("word/document.xml", rels);
        }
    }

    public IEnumerable<object> Parts(IReadOnlySet<string> kinds, CancellationToken ct)
    {
        var parts = RelatedParts();
        bool Wanted(RelatedPart p) => kinds.Contains(p.Problem is null ? p.Kind : "unsupported");
        yield return new
        {
            summary = true,
            headers = parts.Count(p => p.Kind == "header" && p.Root is not null),
            footers = parts.Count(p => p.Kind == "footer" && p.Root is not null),
            footnotes = parts.Where(p => p.Kind == "footnote" && p.Root is not null).Sum(p => Entries(p).Count()),
            endnotes = parts.Where(p => p.Kind == "endnote" && p.Root is not null).Sum(p => Entries(p).Count()),
            comments = parts.Where(p => p.Kind == "comment" && p.Root is not null).Sum(p => Entries(p).Count()),
            skippedNoteSeparators = parts.Where(p => p.Kind is "footnote" or "endnote" && p.Root is not null)
                .Sum(p => p.Root!.Elements().Count(n => NoteSeparators.Contains((string?)n.Attribute(W + "type") ?? ""))),
            unsupportedParts = parts.Count(p => p.Problem is not null),
            kinds = PartKinds.Where(kinds.Contains).ToArray()
        };
        var sections = SectionReferences();
        Dictionary<(string Kind, string Id), List<string>>? anchors = null;
        foreach (var part in parts.Where(Wanted))
        {
            ct.ThrowIfCancellationRequested();
            if (part.Problem is not null)
            {
                yield return new
                {
                    kind = "unsupported",
                    relationshipType = part.RelationshipType,
                    relationshipId = part.RelationshipId,
                    part = part.Part,
                    reason = part.Problem
                };
                continue;
            }
            if (part.Kind is "header" or "footer")
            {
                yield return new
                {
                    kind = part.Kind,
                    part = part.Part,
                    relationshipId = part.RelationshipId,
                    references = sections.GetValueOrDefault(part.RelationshipId) ?? [],
                    blocks = PartBlocks(part, part.Root!.Elements(), part.Part + "#block/")
                };
                continue;
            }
            anchors ??= Anchors(ct);
            foreach (var entry in Entries(part))
            {
                ct.ThrowIfCancellationRequested();
                string id = (string?)entry.Attribute(W + "id") ?? "";
                var anchoredAt = anchors.GetValueOrDefault((part.Kind, id)) ?? [];
                var blocks = PartBlocks(part, entry.Elements(), EntryPrefix(part, entry));
                if (part.Kind == "comment")
                    yield return new
                    {
                        kind = part.Kind,
                        id,
                        part = part.Part,
                        locator = $"{part.Part}#comment/{id}",
                        author = (string?)entry.Attribute(W + "author"),
                        initials = (string?)entry.Attribute(W + "initials"),
                        date = (string?)entry.Attribute(W + "date"),
                        anchors = anchoredAt,
                        anchorStatus = anchoredAt.Count > 0 ? "main-body blocks containing the comment range start/end or reference" : "no anchor found in main-body blocks",
                        blocks
                    };
                else
                    yield return new
                    {
                        kind = part.Kind,
                        id,
                        part = part.Part,
                        locator = $"{part.Part}#{part.Kind}/{id}",
                        anchors = anchoredAt,
                        anchorStatus = anchoredAt.Count > 0 ? "main-body blocks containing the note reference" : "no reference found in main-body blocks",
                        blocks
                    };
            }
        }
    }
}

public partial class Tools
{
    // The Word branch of the read tool (ReadTools.cs); not an MCP tool itself.
    // format: table (lean blocks, the default) or detailed, as for the main body.
    public CallToolResult ReadWordParts(string path, [Description("Any of header, footer, footnote, endnote, comment, unsupported; omit for all.")] string[]? kinds = null, bool includeRuns = false, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default, int? maxPageBytes = null, string format = "table")
        => ReadPage(path, expectedRevision, continuation, pageSize, new
        {
            operation = "word-parts",
            kinds,
            includeRuns,
            format
        }, cancellationToken, p => PartItems(p, kinds, includeRuns, format, cancellationToken), softPageBytes: maxPageBytes ?? PageLimits.SoftPageBytes);

    static IEnumerable<object> PartItems(string path, string[]? kinds, bool includeRuns, string format, CancellationToken ct)
    {
        if (kinds is { Length: 0 or > 6 } || kinds?.Any(k => !WordReader.PartKinds.Contains(k)) == true)
            throw new FoliraException("invalid_input", "kinds must contain 1..6 of header, footer, footnote, endnote, comment, unsupported.", "Omit kinds for all related content or pass supported names.");
        return Parts(path, (kinds ?? WordReader.PartKinds).ToHashSet(StringComparer.Ordinal), includeRuns, LeanWord(format), ct);
    }

    static IEnumerable<object> Parts(string path, HashSet<string> kinds, bool includeRuns, bool lean, CancellationToken ct)
    {
        using var w = new WordReader(path) { IncludeRuns = includeRuns, Lean = lean };
        foreach (var item in w.Parts(kinds, ct))
            yield return item;
    }
}
