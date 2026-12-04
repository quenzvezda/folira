using System.Xml;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Threaded comments of one worksheet, read once so legacy notes can be checked against
// them: Excel writes a legacy placeholder note (author "tc={threadId}", xr:uid = thread id)
// beside every threaded conversation, which must not be reported twice.
internal sealed class ThreadedCommentSet
{
    static readonly XNamespace Revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    internal readonly Dictionary<string, List<object>> ByRelationship = new(StringComparer.Ordinal);
    internal readonly Dictionary<string, string> ReportedRoots = new(StringComparer.OrdinalIgnoreCase);

    internal IEnumerable<object> Items(XElement relation)
        => ByRelationship.TryGetValue((string?)relation.Attribute("Id") ?? "", out var items) ? items : [];

    // Only a note that names a thread root actually reported on the same cell is treated as
    // its placeholder; an unrelated legacy note on that cell is still reported.
    internal bool IsPlaceholder(XElement comment, string? author, string address)
    {
        string? fromAuthor = author is not null && author.StartsWith("tc=", StringComparison.Ordinal) ? author[3..] : null;
        string? fromUid = (string?)comment.Attribute(Revision + "uid");
        return new[] { fromAuthor, fromUid }.Any(id => id is not null && ReportedRoots.TryGetValue(id, out var root) && root == address);
    }
}

public sealed partial class WorkbookReader
{
    static readonly XNamespace TC = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
    const string ThreadedSemantics = "threaded comment conversation: root then replies in stored order; timestamp is the stored dT value without a timezone designator, so no zone is asserted; mentions are not resolved; Excel's legacy placeholder note for a reported thread is omitted";

    static bool IsThreadedRelationship(string type) => type.EndsWith("/threadedComment", StringComparison.Ordinal) || type.EndsWith("/threadedComments", StringComparison.Ordinal);

    ThreadedCommentSet ReadThreadedComments(string sheet, string sheetPart, List<XElement> relationships, CancellationToken ct)
    {
        var set = new ThreadedCommentSet();
        (Dictionary<string, string> Names, string Status)? persons = null;
        foreach (var relation in relationships.Where(r => IsThreadedRelationship((string?)r.Attribute("Type") ?? "")))
        {
            ct.ThrowIfCancellationRequested();
            string id = (string?)relation.Attribute("Id") ?? "";
            List<object> items;
            try
            {
                string part = Resolve(sheetPart, relation);
                var root = Load(zip, part).Root;
                if (root?.Name != TC + "ThreadedComments")
                    throw Unsupported("Threaded comment part root is outside the supported 2018 threadedcomments namespace.");
                persons ??= Persons();
                var roots = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                items = Threads(sheet, part, root, persons.Value, roots, ct);
                // Roots count as reported only once their whole part was read successfully.
                foreach (var pair in roots)
                    set.ReportedRoots.TryAdd(pair.Key, pair.Value);
            }
            catch (Exception e) when (e is FoliraException or InvalidDataException or XmlException)
            {
                items =
                [
                    new
                    {
                        sheet,
                        type = "threaded_comment",
                        supported = false,
                        reason = e is FoliraException ? e.Message : "Threaded comment part is missing or not well-formed XML.",
                        semantics = "threaded comments of this part are not reported; Excel's legacy placeholder notes, if present, are reported as legacy notes"
                    }
                ];
            }
            set.ByRelationship[id] = items;
        }
        return set;
    }

    (Dictionary<string, string> Names, string Status) Persons()
    {
        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var relation = Relationships(zip, "xl/workbook.xml").FirstOrDefault(r => ((string?)r.Attribute("Type"))?.EndsWith("/person", StringComparison.Ordinal) == true);
        if (relation is null)
            return (names, "persons_part_absent");
        try
        {
            var root = Load(zip, Resolve("xl/workbook.xml", relation)).Root;
            if (root?.Name != TC + "personList")
                return (names, "persons_part_unsupported");
            foreach (var person in root.Elements(TC + "person"))
                if ((string?)person.Attribute("id") is string id && (string?)person.Attribute("displayName") is string name)
                    names.TryAdd(id, name);
            return (names, "resolved");
        }
        catch (Exception e) when (e is FoliraException or InvalidDataException or XmlException)
        {
            return (names, "persons_part_unreadable");
        }
    }

    static List<object> Threads(string sheet, string part, XElement root, (Dictionary<string, string> Names, string Status) persons, Dictionary<string, string> reportedRoots, CancellationToken ct)
    {
        var comments = root.Elements(TC + "threadedComment").ToList();
        var byId = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var comment in comments)
            if ((string?)comment.Attribute("id") is string id)
                byId.TryAdd(id, comment);
        // Walk each reply to its root; Excel threads are flat, but a chain is followed with a
        // cycle bound so malformed parents cannot loop.
        string? RootOf(XElement comment)
        {
            var current = comment;
            for (int depth = 0; depth <= comments.Count; depth++)
            {
                string? parent = (string?)current.Attribute("parentId");
                if (parent is null)
                    return (string?)current.Attribute("id");
                if (!byId.TryGetValue(parent, out var next))
                    return null;
                current = next;
            }
            return null;
        }
        var replies = comments.Where(c => c.Attribute("parentId") is not null).GroupBy(RootOf, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key ?? "", g => g.ToList(), StringComparer.OrdinalIgnoreCase);
        var items = new List<object>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var thread in comments.Where(c => c.Attribute("parentId") is null))
        {
            ct.ThrowIfCancellationRequested();
            string? threadId = (string?)thread.Attribute("id");
            // A duplicated root id keeps its replies with the first root only.
            var threadReplies = threadId is not null && seen.Add(threadId) && replies.TryGetValue(threadId, out var list) ? list : [];
            bool resolved = (string?)thread.Attribute("done") is "1" or "true";
            items.Add(ThreadedItem(sheet, part, thread, threadId, "root", 0, threadReplies.Count, resolved, persons, null));
            for (int i = 0; i < threadReplies.Count; i++)
                items.Add(ThreadedItem(sheet, part, threadReplies[i], threadId, "reply", i + 1, null, resolved, persons, null));
            if (threadId is not null && (string?)thread.Attribute("ref") is string address)
                reportedRoots.TryAdd(threadId, address);
        }
        if (replies.TryGetValue("", out var orphans))
            foreach (var orphan in orphans)
                items.Add(ThreadedItem(sheet, part, orphan, null, "reply", null, null, null, persons, "parent_not_found"));
        return items;
    }

    static object ThreadedItem(string sheet, string part, XElement comment, string? threadId, string role, int? position, int? replyCount, bool? resolved,
        (Dictionary<string, string> Names, string Status) persons, string? parentStatus)
    {
        string address = (string?)comment.Attribute("ref") ?? throw Unsupported("A threaded comment has no cell reference.");
        try { Address(address); }
        catch (ArgumentException) { throw Unsupported("A threaded comment has an invalid cell reference."); }
        string text = comment.Element(TC + "text")?.Value ?? "";
        TextBound(text);
        string? personId = (string?)comment.Attribute("personId");
        string? author = personId is not null && persons.Names.TryGetValue(personId, out var name) ? name : null;
        string authorStatus = persons.Status != "resolved" ? persons.Status : personId is null ? "person_id_absent" : author is null ? "person_not_found" : "resolved";
        return new
        {
            sheet,
            address,
            locator = part + "#" + address,
            type = "threaded_comment",
            supported = true,
            threadId,
            commentId = (string?)comment.Attribute("id"),
            parentId = (string?)comment.Attribute("parentId"),
            role,
            position,
            replyCount,
            resolved,
            author,
            authorStatus,
            personId,
            timestamp = (string?)comment.Attribute("dT"),
            text,
            parentStatus,
            semantics = ThreadedSemantics
        };
    }
}
