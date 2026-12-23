using System.ComponentModel;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using static Folira.ReadingPackage;

namespace Folira;

// Navigation over a Word document without paging every block: text search returning
// block locators with bounded context, and a headings-only outline.
public sealed partial class WordReader
{
    internal const string BodyPrefix = "word/document.xml#body/block/";
    internal const int MaxQueryLength = 1000;
    internal const int MaxContextChars = 500;
    internal const int MaxSearchMatches = 1000;

    IEnumerable<XElement> BodyElements()
        => (document.Root?.Element(W + "body") ?? throw new InvalidDataException("Word body missing")).Elements().Where(n => n.Name != W + "sectPr");

    /// <summary>
    /// Every block in document order with its read locator, descending into table
    /// cells with the same nesting bound as read.
    /// </summary>
    static IEnumerable<(string Locator, XElement Node)> Walk(IEnumerable<XElement> nodes, string prefix, int depth = 0)
    {
        int index = 0;
        foreach (var node in nodes)
        {
            string locator = prefix + ++index;
            yield return (locator, node);
            if (node.Name != W + "tbl")
                continue;
            if (depth >= 8)
                throw Unsupported("Nested Word table depth exceeds 8.");
            int row = 0;
            foreach (var tr in node.Elements(W + "tr"))
            {
                row++;
                int cell = 0;
                foreach (var tc in tr.Elements(W + "tc"))
                {
                    cell++;
                    var children = tc.Elements().Where(n => n.Name != W + "tcPr");
                    foreach (var nested in Walk(children, $"{locator}/row/{row}/cell/{cell}/block/", depth + 1))
                        yield return nested;
                }
            }
        }
    }

    /// <summary>Containers searched by search: the body, optionally related parts.</summary>
    IEnumerable<(string Prefix, string Area, IEnumerable<XElement> Nodes)> SearchContainers(bool includeParts)
    {
        yield return (BodyPrefix, "body", BodyElements());
        if (!includeParts)
            yield break;
        foreach (var container in PartContainers())
            yield return container;
    }

    public IEnumerable<object> FindText(string query, bool ignoreCase, int contextChars, int maxMatches, bool includeParts, CancellationToken ct)
    {
        var comparison = ignoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var matches = new List<object>();
        int total = 0, paragraphs = 0, unsupported = 0;
        // reader: this document, or the reader of imported content, which has styles of its own.
        void Find(WordReader reader, IEnumerable<XElement> nodes, string prefix, string area)
        {
            foreach (var (locator, node) in Walk(nodes, prefix))
            {
                ct.ThrowIfCancellationRequested();
                if (node.Name == W + "tbl")
                    continue;
                if (IsImport(node) && node.Parent?.Name == W + "body" && reader == this
                    && Imported(node, int.Parse(locator[BodyPrefix.Length..], System.Globalization.CultureInfo.InvariantCulture), ct).Reader is { } imported)
                {
                    Find(imported, imported.BodyElements(), locator + ImportSegment, area);
                    continue;
                }
                if (node.Name != W + "p")
                {
                    unsupported++;
                    continue;
                }
                paragraphs++;
                string text = reader.ParagraphText(node);
                int at = text.IndexOf(query, comparison);
                if (at < 0)
                    continue;
                var (level, _) = reader.Outline(node);
                // Non-overlapping matches; an ordinal match always has the query's length.
                for (; at >= 0; at = text.IndexOf(query, at + query.Length, comparison))
                {
                    total++;
                    if (matches.Count < maxMatches)
                        matches.Add(Match(text, at, query.Length, contextChars, locator, area, level));
                }
            }
        }
        foreach (var (prefix, area, nodes) in SearchContainers(includeParts))
            Find(this, nodes, prefix, area);
        yield return new
        {
            summary = true,
            matchCount = total,
            returnedMatches = matches.Count,
            maxMatches,
            matchesTruncated = total > matches.Count,
            searchedParagraphs = paragraphs,
            unsupportedBlocksNotSearched = unsupported
        };
        foreach (var match in matches)
            yield return match;
    }

    static object Match(string text, int at, int length, int contextChars, string locator, string area, int? level)
    {
        int start = Math.Max(0, at - contextChars), end = Math.Min(text.Length, at + length + contextChars);
        // Never split a surrogate pair at a context boundary.
        if (start > 0 && char.IsLowSurrogate(text[start]))
            start--;
        if (end < text.Length && char.IsLowSurrogate(text[end]))
            end++;
        int slash = locator.IndexOf("/row/", StringComparison.Ordinal);
        // editLocator stays null outside the body and in imported content (documented); headingLevel is omitted for paragraphs.
        bool editable = area == "body" && !locator.Contains(ImportSegment, StringComparison.Ordinal);
        var found = new Dictionary<string, object?>
        {
            ["locator"] = locator,
            ["area"] = area,
            ["editLocator"] = editable ? slash < 0 ? locator : locator[..slash] : null,
            ["blockType"] = level is null ? "paragraph" : "heading"
        };
        if (level is not null) found["headingLevel"] = level + 1;
        found["offset"] = at;
        found["length"] = length;
        found["textLength"] = text.Length;
        found["before"] = text[start..at];
        found["match"] = text.Substring(at, length);
        found["after"] = text[(at + length)..end];
        return found;
    }

    public IEnumerable<object> HeadingOutline(int maxLevel, CancellationToken ct)
    {
        var headings = new List<object>();
        int blocks = 0, styleProblems = 0;
        foreach (var node in BodyElements())
        {
            ct.ThrowIfCancellationRequested();
            blocks++;
            if (IsImport(node) && Imported(node, blocks, ct).Reader is { } imported)
            {
                int index = 0;
                foreach (var child in imported.BodyElements())
                    Add(imported, child, BodyPrefix + blocks + ImportSegment + ++index);
            }
            else Add(this, node, BodyPrefix + blocks);
        }
        void Add(WordReader reader, XElement node, string locator)
        {
            if (node.Name != W + "p")
                return;
            var (level, problem) = reader.Outline(node);
            if (problem is not null)
                styleProblems++;
            if (level is null || level + 1 > maxLevel)
                return;
            var heading = new Dictionary<string, object?>
            {
                ["locator"] = locator,
                ["block"] = blocks,
                ["level"] = level + 1
            };
            if ((string?)node.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val") is { } styleId) heading["styleId"] = styleId;
            if (reader.ListItem(node)?.Label is { } label) heading["label"] = label;
            heading["text"] = reader.ParagraphText(node);
            headings.Add(heading);
        }
        yield return new
        {
            summary = true,
            bodyBlocks = blocks,
            headingCount = headings.Count,
            maxLevel,
            unresolvedStyleChains = styleProblems
        };
        foreach (var heading in headings)
            yield return heading;
    }
}

public partial class Tools
{
    // The Word branch of the search tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult FindWordText(string path, string query, [WordTextMatches] string match = "exact", int contextChars = 60, int maxMatches = 100, [WordScopes] string scope = "body", [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default)
        => ReadPage(path, expectedRevision, continuation, pageSize, new
        {
            operation = "word-find",
            query,
            match,
            contextChars,
            maxMatches,
            scope
        }, cancellationToken, p => WordSearchItems(p, query, match, contextChars, maxMatches, scope, cancellationToken));

    static IEnumerable<object> WordSearchItems(string path, string query, string match, int contextChars, int maxMatches, string scope, CancellationToken ct)
    {
        if (string.IsNullOrEmpty(query) || query.Length > WordReader.MaxQueryLength || query.Any(c => c < 32 && c is not ('\t' or '\n')))
            throw new FoliraException("invalid_input", "query must be 1..1000 characters without control characters other than tab/newline.", "Supply a shorter plain-text query.");
        if (match is not ("exact" or "ignoreCase"))
            throw new FoliraException("invalid_input", "match must be exact or ignoreCase.", "Use exact or ignoreCase.");
        if (contextChars is < 0 or > WordReader.MaxContextChars || maxMatches is < 1 or > WordReader.MaxSearchMatches)
            throw new FoliraException("invalid_input", "contextChars must be 0..500 and maxMatches 1..1000.", "Use bounded context and match counts.");
        if (scope is not ("body" or "all"))
            throw new FoliraException("invalid_input", "scope must be body or all.", "Use body or all.");
        return Search(path, query, match == "ignoreCase", contextChars, maxMatches, scope == "all", ct);
    }

    static IEnumerable<object> Search(string path, string query, bool ignoreCase, int contextChars, int maxMatches, bool includeParts, CancellationToken ct)
    {
        using var w = new WordReader(path);
        foreach (var item in w.FindText(query, ignoreCase, contextChars, maxMatches, includeParts, ct))
            yield return item;
    }

    // The Word branch of the inspect tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult ReadWordOutline(string path, int maxLevel = 9, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default)
        => ReadPage(path, expectedRevision, continuation, pageSize, new
        {
            operation = "word-outline",
            maxLevel
        }, cancellationToken, p => OutlineItems(p, maxLevel, cancellationToken), inspect: true);

    static IEnumerable<object> OutlineItems(string path, int maxLevel, CancellationToken ct)
    {
        if (maxLevel is < 1 or > 9)
            throw new FoliraException("invalid_input", "maxLevel must be 1..9.", "Use a heading level between 1 and 9.");
        return Outline(path, maxLevel, ct);
    }

    static IEnumerable<object> Outline(string path, int maxLevel, CancellationToken ct)
    {
        using var w = new WordReader(path);
        foreach (var item in w.HeadingOutline(maxLevel, ct))
            yield return item;
    }
}
