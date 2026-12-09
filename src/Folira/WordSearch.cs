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
    /// Every block in document order with its read_word locator, descending into table
    /// cells with the same nesting bound as read_word.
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

    /// <summary>Containers searched by find_word_text: the body, optionally related parts.</summary>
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
        foreach (var (prefix, area, nodes) in SearchContainers(includeParts))
        {
            foreach (var (locator, node) in Walk(nodes, prefix))
            {
                ct.ThrowIfCancellationRequested();
                if (node.Name == W + "tbl")
                    continue;
                if (node.Name != W + "p")
                {
                    unsupported++;
                    continue;
                }
                paragraphs++;
                string text = ParagraphText(node);
                int at = text.IndexOf(query, comparison);
                if (at < 0)
                    continue;
                var (level, _) = Outline(node);
                // Non-overlapping matches; an ordinal match always has the query's length.
                for (; at >= 0; at = text.IndexOf(query, at + query.Length, comparison))
                {
                    total++;
                    if (matches.Count < maxMatches)
                        matches.Add(Match(text, at, query.Length, contextChars, locator, area, level));
                }
            }
        }
        yield return new
        {
            summary = true,
            matching = ignoreCase ? "ordinal case-insensitive (simple case folding) within one paragraph's extracted text" : "exact ordinal within one paragraph's extracted text",
            matchCount = total,
            returnedMatches = matches.Count,
            maxMatches,
            matchesTruncated = total > matches.Count,
            searchedParagraphs = paragraphs,
            unsupportedBlocksNotSearched = unsupported,
            scope = includeParts ? "main body including table cells, then headers/footers/footnotes/endnotes/comments" : "main body including table cells"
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
        return new
        {
            locator,
            area,
            editLocator = area == "body" ? slash < 0 ? locator : locator[..slash] : null,
            blockType = level is null ? "paragraph" : "heading",
            headingLevel = level + 1,
            offset = at,
            length,
            textLength = text.Length,
            before = text[start..at],
            match = text.Substring(at, length),
            after = text[(at + length)..end]
        };
    }

    public IEnumerable<object> HeadingOutline(int maxLevel, CancellationToken ct)
    {
        var headings = new List<object>();
        int blocks = 0, styleProblems = 0;
        foreach (var node in BodyElements())
        {
            ct.ThrowIfCancellationRequested();
            blocks++;
            if (node.Name != W + "p")
                continue;
            var (level, problem) = Outline(node);
            if (problem is not null)
                styleProblems++;
            if (level is null || level + 1 > maxLevel)
                continue;
            headings.Add(new
            {
                locator = BodyPrefix + blocks,
                block = blocks,
                level = level + 1,
                styleId = (string?)node.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val"),
                text = ParagraphText(node)
            });
        }
        yield return new
        {
            summary = true,
            bodyBlocks = blocks,
            headingCount = headings.Count,
            maxLevel,
            unresolvedStyleChains = styleProblems,
            scope = "top-level main-body paragraphs; headings inside tables are not listed; use block with read_word startBlock"
        };
        foreach (var heading in headings)
            yield return heading;
    }
}

public partial class Tools
{
    [McpServerTool(Name = "find_word_text", Title = "Find text in Word document",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Search DOCX paragraph text and return paragraph locators with bounded context; editLocator names "
        + "the block to pass to edit_word, and replace_word_text changes matches in place. match exact "
        + "(default) or ignoreCase; matches never span paragraphs. scope=all adds headers, footers, notes "
        + "and comments. The first item has the complete matchCount.")]
    public CallToolResult FindWordText(string path, string query, [WordTextMatches] string match = "exact", int contextChars = 60, int maxMatches = 100, [WordScopes] string scope = "body", [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, string? sessionId = null, CancellationToken cancellationToken = default)
        => ReadPage(path, expectedRevision, sessionId, continuation, pageSize, new
        {
            operation = "word-find",
            query,
            match,
            contextChars,
            maxMatches,
            scope
        }, ["Searches extracted paragraph text: deleted revision text excluded, fields not evaluated, numbering labels not included", "Unsupported top-level blocks (for example content controls) are counted, not searched", "Offsets are UTF-16 positions in the paragraph text returned by read_word"], cancellationToken, p => WordSearchItems(p, query, match, contextChars, maxMatches, scope, cancellationToken));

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

    [McpServerTool(Name = "read_word_outline", Title = "Read Word outline",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("List the headings of a DOCX main body with locator, block number (use as read_word startBlock), "
        + "level, style and text. Use it to navigate a long document before reading blocks. Levels come "
        + "from direct outline levels, then the paragraph style chain; maxLevel filters deeper headings. "
        + "The first item summarizes counts.")]
    public CallToolResult ReadWordOutline(string path, int maxLevel = 9, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, string? sessionId = null, CancellationToken cancellationToken = default)
        => ReadPage(path, expectedRevision, sessionId, continuation, pageSize, new
        {
            operation = "word-outline",
            maxLevel
        }, ["Headings from outline levels only; numbering labels and TOC fields are not evaluated", "Headings inside tables, content controls and related parts are not listed"], cancellationToken, p => OutlineItems(p, maxLevel, cancellationToken));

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
