using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;

namespace Folira;

public static partial class WordVerification
{
    // Replies and resolved state of comments from commentsExtended, matched by paragraph id.
    static async Task CommentThreads(Tools tools, string directory)
    {
        XNamespace w14 = "http://schemas.microsoft.com/office/word/2010/wordml", w15 = "http://schemas.microsoft.com/office/word/2012/wordml";
        const string Extended = "word/commentsExtended.xml", ExtendedType = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
        const string WordMl = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        XElement Comment(int id, params string?[] paragraphs) => new(W + "comment", new XAttribute(W + "id", id), new XAttribute(W + "author", "Synthetic Reviewer"),
            paragraphs.Select(p => new XElement(W + "p", p is null ? null : new XAttribute(w14 + "paraId", p), new XElement(W + "r", new XElement(W + "t", "Comment " + id)))));
        XElement Entry(string paragraph, string? parent = null, string? done = null) => new(w15 + "commentEx", new XAttribute(w15 + "paraId", paragraph),
            parent is null ? null : new XAttribute(w15 + "paraIdParent", parent), done is null ? null : new XAttribute(w15 + "done", done));
        async Task<string> Document(string name, XElement[] comments, XElement[]? entries)
        {
            string path = Path.Combine(directory, name + ".docx");
            Data(await tools.CreateWord(path, new([new("paragraph", "Commented text")])));
            AddPart(path, "word/comments.xml", new XElement(W + "comments", new XAttribute(XNamespace.Xmlns + "w", W), new XAttribute(XNamespace.Xmlns + "w14", w14), comments),
                WordMl + "comments+xml", "comments", "threads1");
            if (entries is not null)
                AddPart(path, Extended, new XElement(w15 + "commentsEx", new XAttribute(XNamespace.Xmlns + "w15", w15), entries), WordMl + "commentsExtended+xml", ExtendedType, "threads2");
            return path;
        }
        JsonElement[] Read(string path) => Items(tools.ReadWordParts(path, ["comment"])).EnumerateArray().ToArray();
        // One comment as id:parentId:parentStatus:resolved, "-" for an omitted field.
        static string State(JsonElement item)
        {
            string Field(string name) => item.TryGetProperty(name, out var value) ? value.ToString().ToLowerInvariant() : "-";
            return string.Join(":", Field("id"), Field("parentId"), Field("parentStatus"), Field("resolved"));
        }
        void States(JsonElement[] items, string expected, string label)
        {
            string actual = string.Join(" ", items.Skip(1).Select(State));
            Check(actual == expected, label + (actual == expected ? "" : " (actual " + actual + ")"));
        }
        void Threads(JsonElement[] items, string expected, string label)
        {
            string actual = items[0].TryGetProperty("commentThreads", out var threads) ? threads.GetRawText() : "none";
            Check(actual == expected, label + (actual == expected ? "" : " (actual " + actual + ")"));
        }

        string threaded = await Document("comment-threads",
            [Comment(3, "0000000A", "0000000B"), Comment(4, "0000000C"), Comment(7, "0000000D"), Comment(9, "0000000E"), Comment(18, "0000000F"), Comment(20, "00000010")],
            // Ids differ in case; the reply 9 answers a reply; reply 7 stores its own open state.
            [Entry("0000000b", done: "1"), Entry("0000000C", done: "0"), Entry("0000000D", "0000000B", "0"), Entry("0000000E", "0000000d", "0"), Entry("0000000F", done: "true"), Entry("00000010")]);
        AddPart(threaded, "word/people.xml", new XElement(w15 + "people", new XAttribute(XNamespace.Xmlns + "w15", w15)), WordMl + "people+xml", "http://schemas.microsoft.com/office/2011/relationships/people", "threads3");
        AddRelationship(threaded, "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds", "commentsIds.xml", "threads4");
        AddRelationship(threaded, "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible", "commentsExtensible.xml", "threads5");
        string revision = Revision(threaded);
        var read = Read(threaded);
        States(read, "3:-:-:true 4:-:-:false 7:3:-:true 9:7:-:true 18:-:-:true 20:-:-:false", "comments keep stored order; replies name their parent and take the resolved state of their thread");
        Threads(read, "{\"status\":\"read\",\"replies\":2,\"resolvedThreads\":2,\"unmatchedComments\":0}", "summary counts replies and resolved threads");
        Check(read[0].GetProperty("unsupportedParts").GetInt32() == 0 && !read[0].TryGetProperty("unsupported", out _), "comment metadata parts are not reported as unsupported");
        var notes = Items(tools.ReadWordParts(threaded, ["footnote"]));
        Check(notes.GetArrayLength() == 1 && notes[0].GetProperty("comments").GetInt32() == 6 && !notes[0].TryGetProperty("commentThreads", out _), "thread status is stated only when comments are read");
        Check(Revision(threaded) == revision, "reading comment threads leaves the source unchanged");

        var broken = Read(await Document("comment-chains",
            [Comment(0, "0000000A"), Comment(1, "0000000B"), Comment(2, "0000000C"), Comment(3, "0000000D"), Comment(4, "0000000E"), Comment(5, "0000000F"), Comment(6, "00000011"), Comment(7, (string?)null), Comment(8, "00000013"), Comment(9, "00000014")],
            // 0 -> missing, 1 -> 0; 2 <-> 3, 4 -> 2; 5 -> 5; 6 and 7 have no entry; 8 -> 6; 9 has an unknown state.
            [Entry("0000000A", "DEADBEEF", "1"), Entry("0000000B", "0000000A", "1"), Entry("0000000C", "0000000D", "1"), Entry("0000000D", "0000000C", "1"), Entry("0000000E", "0000000C", "1"),
                Entry("0000000F", "0000000F", "1"), Entry("00000013", "00000011", "1"), Entry("00000014", done: "maybe"), new XElement(w15 + "commentEx")]));
        States(broken, "0:-:parent_not_found:- 1:0:parent_not_found:- 2:-:parent_cycle:- 3:-:parent_cycle:- 4:-:parent_cycle:- 5:-:parent_cycle:- 6:-:-:- 7:-:-:- 8:6:-:- 9:-:-:-",
            "dangling and circular parents are named and no resolved state is invented");
        Threads(broken, "{\"status\":\"partial\",\"replies\":7,\"resolvedThreads\":0,\"unmatchedComments\":2}", "summary counts comments without thread data");

        var absent = Read(await Document("comment-no-threads", [Comment(0, "0000000A")], null));
        States(absent, "0:-:-:-", "a document without commentsExtended states no resolved value");
        Threads(absent, "{\"status\":\"absent\"}", "summary says that the document stores no thread data");

        string malformed = await Document("comment-malformed", [Comment(0, "0000000A")], [Entry("0000000A", done: "1")]);
        using (var zip = ZipFile.Open(malformed, ZipArchiveMode.Update))
        {
            zip.GetEntry(Extended)!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(Extended).Open());
            writer.Write("<w15:commentsEx");
        }
        string missing = await Document("comment-missing", [Comment(0, "0000000A")], null);
        AddRelationship(missing, ExtendedType, "commentsExtended.xml", "threads2");
        string foreign = await Document("comment-foreign", [Comment(0, "0000000A")], [Entry("0000000A", done: "1")]);
        Modify(foreign, Extended, x => x.Root!.Name = "other");
        foreach (var (path, label) in new[] { (malformed, "malformed"), (missing, "missing"), (foreign, "foreign") })
        {
            var items = Read(path);
            States(items, "0:-:-:-", $"a {label} commentsExtended part states no resolved value");
            Threads(items, "{\"status\":\"unreadable\"}", $"a {label} commentsExtended part is visible in the comment summary");
            var listed = Items(tools.ReadWordParts(path, ["unsupported"]));
            Check(items[0].GetProperty("unsupportedParts").GetInt32() == 1 && items[0].GetProperty("unsupported")[0].GetString() == "commentsExtended"
                && listed.GetArrayLength() == 2 && listed[1].GetProperty("reason").GetString()!.StartsWith("comment replies and resolved state not read"), $"a {label} commentsExtended part is named as unsupported with its reason");
        }
    }
}
