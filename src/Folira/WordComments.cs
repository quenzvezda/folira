using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Reply links and resolved state of Word comments, from the commentsExtended part. An entry
// names a comment by the w14:paraId of one of its paragraphs (Word uses the last one).
// Nothing is guessed: a comment without an entry has no state, and a reply whose parent chain
// is broken or circular says so instead of naming a root.
public sealed partial class WordReader
{
    static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml", W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
    internal const string CommentParentMissing = "parent_not_found", CommentParentCycle = "parent_cycle";

    /// <summary>State of one comment; Matched is false when no commentsExtended entry names it.</summary>
    sealed record CommentState(bool Matched, bool IsReply, string? ParentId, string? ParentStatus, bool? Resolved);

    // The end of a parent chain, shared by every comment on it.
    sealed record ThreadEnd(string? Problem, bool? Resolved);

    // Roots of readable commentsExtended parts, filled by RelatedParts.
    readonly List<XElement> commentsExtended = [];
    Dictionary<XElement, CommentState>? commentStates;

    Dictionary<XElement, CommentState> CommentStates()
    {
        if (commentStates is not null)
            return commentStates;
        var comments = RelatedParts().Where(p => p.Kind == "comment" && p.Root is not null).SelectMany(Entries).ToList();
        var entries = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in commentsExtended.SelectMany(r => r.Elements(W15 + "commentEx")))
            if (ParagraphId(entry, W15 + "paraId") is { } id)
                entries.TryAdd(id, entry);
        var owners = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        var entryOf = new Dictionary<XElement, XElement>();
        foreach (var comment in comments)
            foreach (var paragraph in comment.Descendants(W + "p"))
                if (ParagraphId(paragraph, W14 + "paraId") is { } id)
                {
                    owners.TryAdd(id, comment);
                    // The entry of the last paragraph that has one wins.
                    if (entries.TryGetValue(id, out var entry))
                        entryOf[comment] = entry;
                }

        string? ParentKey(XElement comment) => entryOf.TryGetValue(comment, out var entry) ? ParagraphId(entry, W15 + "paraIdParent") : null;
        var ends = new Dictionary<XElement, ThreadEnd>();
        ThreadEnd End(XElement comment)
        {
            // Every comment is walked once: the result holds for the whole chain.
            var chain = new HashSet<XElement>();
            var current = comment;
            ThreadEnd? end;
            while (!ends.TryGetValue(current, out end))
            {
                if (!chain.Add(current))
                    end = new(CommentParentCycle, null);
                else if (ParentKey(current) is not { } key)
                    end = new(null, entryOf.TryGetValue(current, out var entry) ? Done(entry) : null);
                else if (owners.TryGetValue(key, out var parent))
                {
                    current = parent;
                    continue;
                }
                else
                    end = new(CommentParentMissing, null);
                break;
            }
            foreach (var member in chain)
                ends[member] = end!;
            return end!;
        }

        var states = new Dictionary<XElement, CommentState>();
        foreach (var comment in comments)
        {
            string? key = ParentKey(comment);
            var end = End(comment);
            string? parentId = key is not null && end.Problem != CommentParentCycle && owners.TryGetValue(key, out var parent) ? (string?)parent.Attribute(W + "id") : null;
            states[comment] = new(entryOf.ContainsKey(comment), key is not null, parentId, end.Problem, end.Resolved);
        }
        return commentStates = states;
    }

    static string? ParagraphId(XElement element, XName name) => ((string?)element.Attribute(name)).NullIfBlank()?.Trim();

    // w15:done is an on/off value and absent means open; any other value is unknown.
    static bool? Done(XElement entry) => ((string?)entry.Attribute(W15 + "done"))?.Trim().ToLowerInvariant() switch
    {
        null or "0" or "false" or "off" => false,
        "1" or "true" or "on" => true,
        _ => null
    };

    /// <summary>
    /// Where the reply and resolved data of the comments comes from: read (every comment has an
    /// entry), partial (some have none), unreadable (the part is listed as unsupported) or absent.
    /// </summary>
    object CommentThreads()
    {
        var states = CommentStates().Values;
        if (commentsExtended.Count == 0)
            return new { status = RelatedParts().Any(p => p.Problem is not null && RelationshipName(p.RelationshipType) == "commentsExtended") ? "unreadable" : "absent" };
        int unmatched = states.Count(s => !s.Matched);
        return new
        {
            status = unmatched == 0 ? "read" : "partial",
            replies = states.Count(s => s.IsReply),
            resolvedThreads = states.Count(s => !s.IsReply && s.Resolved == true),
            unmatchedComments = unmatched
        };
    }
}
