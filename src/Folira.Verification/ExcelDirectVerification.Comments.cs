using System.IO.Compression;
using System.Text.Json;
using static Folira.ReadingPackage;

namespace Folira;

public static partial class ExcelDirectVerification
{
    const string Threaded = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

    // Goal 5: threaded conversations with persons, replies, state and placeholder handling.
    static object ThreadedCommentChecks(string directory, Tools tools)
    {
        const string T1 = "{10000000-0000-0000-0000-000000000001}", T2 = "{10000000-0000-0000-0000-000000000002}";
        const string P1 = "{20000000-0000-0000-0000-000000000001}", P2 = "{20000000-0000-0000-0000-000000000002}";
        string placeholder = "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel.\n\nComment:\n    ";
        string legacy = $"<comments xmlns='{S}' xmlns:xr='http://schemas.microsoft.com/office/spreadsheetml/2014/revision'>" +
            $"<authors><author>tc={T1}</author><author>tc={T2}</author><author>Casey Legacy</author><author>tc={{30000000-0000-0000-0000-00000000DEAD}}</author></authors><commentList>" +
            $"<comment ref='A1' authorId='0' shapeId='0' xr:uid='{T1}'><text><t xml:space='preserve'>{placeholder}Please confirm totals</t></text></comment>" +
            $"<comment ref='B2' authorId='1'><text><t xml:space='preserve'>{placeholder}Second thread</t></text></comment>" +
            "<comment ref='C3' authorId='2'><text><r><t>Genuine </t></r><r><t>legacy note</t></r></text></comment>" +
            "<comment ref='D4' authorId='3'><text><t>Placeholder for a thread that is not present</t></text></comment>" +
            "<comment ref='E5' authorId='0'><text><t>Names T1 but sits on another cell</t></text></comment>" +
            "</commentList></comments>";
        string threads = $"<ThreadedComments xmlns='{Threaded}'>" +
            $"<threadedComment ref='A1' dT='2026-11-20T09:15:00.00' personId='{P1}' id='{T1}' done='1'><text>Please confirm totals</text></threadedComment>" +
            $"<threadedComment ref='A1' dT='2026-11-20T10:00:00.00' personId='{P2}' id='{{10000000-0000-0000-0000-0000000000A1}}' parentId='{T1}'><text>Confirmed</text></threadedComment>" +
            $"<threadedComment ref='B2' dT='2026-11-21T08:00:00.00' personId='{P2}' id='{T2}'><text>Second thread</text></threadedComment>" +
            $"<threadedComment ref='A1' dT='2026-11-22T08:00:00.00' personId='{{20000000-0000-0000-0000-0000000000FF}}' id='{{10000000-0000-0000-0000-0000000000A2}}' parentId='{T1}'><text>Late reply</text></threadedComment>" +
            $"<threadedComment ref='C3' dT='2026-11-23T08:00:00.00' personId='{P1}' id='{{10000000-0000-0000-0000-0000000000A3}}' parentId='{{10000000-0000-0000-0000-00000000FFFF}}'><text>Orphan reply</text></threadedComment>" +
            "</ThreadedComments>";
        string persons = $"<personList xmlns='{Threaded}'><person displayName='Avery Synthetic' id='{P1}' userId='avery@example.invalid' providerId='None'/><person displayName='Blake Synthetic' id='{P2}' userId='blake@example.invalid' providerId='None'/></personList>";
        string sheetRelationships = $"<Relationship Id='note' Type='{R}/comments' Target='../comments1.xml'/>" +
            "<Relationship Id='thread' Type='http://schemas.microsoft.com/office/2017/10/relationships/threadedComment' Target='../threadedComments/threadedComment1.xml'/>";
        string path = Path.Combine(directory, "threads.xlsx");
        Package(path, [new("Review", Sheet(TextRow(1, "Total")), sheetRelationships)], parts: new()
        {
            ["xl/comments1.xml"] = (legacy, null),
            ["xl/threadedComments/threadedComment1.xml"] = (threads, null),
            ["xl/persons/person.xml"] = (persons, null)
        }, workbookRelationships: "<Relationship Id='persons' Type='http://schemas.microsoft.com/office/2017/10/relationships/person' Target='persons/person.xml'/>");
        string before = Hash(path);

        var items = Items(tools.ReadComments(path, "Review")).EnumerateArray().ToArray();
        string Describe(JsonElement i) => i.GetProperty("type").GetString() == "legacy_note" ? "note:" + i.GetProperty("address").GetString() : i.GetProperty("role").GetString() + ":" + i.GetProperty("text").GetString();
        Check(items.Select(Describe).SequenceEqual(["note:C3", "note:D4", "note:E5", "root:Please confirm totals", "reply:Confirmed", "reply:Late reply", "root:Second thread", "reply:Orphan reply"]),
            "legacy notes keep their order; threads list root then replies; Excel placeholder notes for reported threads are omitted");
        Check(items[0].GetProperty("text").GetString() == "Genuine legacy note" && items[0].GetProperty("author").GetString() == "Casey Legacy" && items.All(i => !i.GetProperty("text").GetString()!.StartsWith("[Threaded comment]")),
            "genuine legacy note unchanged and no placeholder text is double-reported");
        Check(items[1].GetProperty("author").GetString()!.StartsWith("tc=") && items[2].GetProperty("address").GetString() == "E5",
            "a placeholder naming an absent thread, or a different cell, is still reported as a legacy note");
        var root = items[3];
        Check(root.GetProperty("threadId").GetString() == T1 && root.GetProperty("replyCount").GetInt32() == 2 && root.GetProperty("resolved").GetBoolean() &&
            root.GetProperty("author").GetString() == "Avery Synthetic" && root.GetProperty("authorStatus").GetString() == "resolved" && root.GetProperty("timestamp").GetString() == "2026-11-20T09:15:00.00" &&
            root.GetProperty("locator").GetString() == "xl/threadedComments/threadedComment1.xml#A1" && root.GetProperty("parentId").ValueKind == JsonValueKind.Null,
            "thread root carries id, reply count, resolved state, resolved author, stored timestamp and cell locator");
        Check(items[4].GetProperty("position").GetInt32() == 1 && items[4].GetProperty("threadId").GetString() == T1 && items[4].GetProperty("parentId").GetString() == T1 &&
            items[4].GetProperty("author").GetString() == "Blake Synthetic" && items[4].GetProperty("resolved").GetBoolean(), "first reply in stored order with thread state");
        Check(items[5].GetProperty("position").GetInt32() == 2 && items[5].GetProperty("author").ValueKind == JsonValueKind.Null && items[5].GetProperty("authorStatus").GetString() == "person_not_found",
            "reply stored after another thread still joins its root; unknown person reported, not guessed");
        Check(!items[6].GetProperty("resolved").GetBoolean() && items[6].GetProperty("replyCount").GetInt32() == 0, "unresolved thread without replies");
        Check(items[7].GetProperty("threadId").ValueKind == JsonValueKind.Null && items[7].GetProperty("parentStatus").GetString() == "parent_not_found" && items[7].GetProperty("resolved").ValueKind == JsonValueKind.Null,
            "orphan reply reported last with an explicit parent status");
        Check(items.Where(i => i.GetProperty("type").GetString() == "threaded_comment").All(i => !i.TryGetProperty("semantics", out _) && !i.GetProperty("timestamp").GetString()!.EndsWith('Z')),
            "threaded items carry the stored timestamp without an asserted zone; the timestamp semantics are documented, not repeated per item");

        var collected = new List<JsonElement>();
        string? cursor = null;
        do
        {
            var page = Page(tools.ReadComments(path, "Review", pageSize: 3, continuation: cursor));
            collected.AddRange(page.GetProperty("items").EnumerateArray());
            cursor = Next(page);
        } while (cursor is not null);
        Check(JsonSerializer.Serialize(collected) == JsonSerializer.Serialize(items), "comment pages reproduce the full conversation sequence");

        string unsupported = Path.Combine(directory, "threads-unsupported.xlsx");
        File.Copy(path, unsupported);
        using (var zip = ZipFile.Open(unsupported, ZipArchiveMode.Update))
            ReadingFixtures.Put(zip, "xl/threadedComments/threadedComment1.xml", threads.Replace(Threaded, "http://example.invalid/threadedcomments"));
        var fallback = Items(tools.ReadComments(unsupported, "Review")).EnumerateArray().ToArray();
        Check(fallback.Count(i => i.GetProperty("type").GetString() == "legacy_note") == 5 && fallback.Single(i => i.GetProperty("type").GetString() == "threaded_comment").GetProperty("supported").GetBoolean() == false,
            "unsupported threaded part is reported and its placeholder notes stay visible as legacy notes");

        string partial = Path.Combine(directory, "threads-partial.xlsx");
        File.Copy(path, partial);
        using (var zip = ZipFile.Open(partial, ZipArchiveMode.Update))
            ReadingFixtures.Put(zip, "xl/threadedComments/threadedComment1.xml", threads.Replace("<text>Second thread</text>", "<text>" + new string('x', 64001) + "</text>"));
        var partialItems = Items(tools.ReadComments(partial, "Review")).EnumerateArray().ToArray();
        Check(partialItems.Count(i => i.GetProperty("type").GetString() == "legacy_note") == 5 && partialItems.Any(i => i.GetProperty("type").GetString() == "legacy_note" && i.GetProperty("address").GetString() == "A1"),
            "a threaded part that fails midway reports no thread, so even its first thread's placeholder note stays visible");

        string badAddress = Path.Combine(directory, "threads-bad-address.xlsx");
        File.Copy(path, badAddress);
        using (var zip = ZipFile.Open(badAddress, ZipArchiveMode.Update))
            ReadingFixtures.Put(zip, "xl/threadedComments/threadedComment1.xml", threads.Replace("ref='B2'", "ref='Sheet1!B2'"));
        var badItems = Items(tools.ReadComments(badAddress, "Review")).EnumerateArray().ToArray();
        Check(badItems.Count(i => i.GetProperty("type").GetString() == "legacy_note") == 5 && badItems.Single(i => i.GetProperty("type").GetString() == "threaded_comment") is var bad &&
            !bad.GetProperty("supported").GetBoolean() && bad.GetProperty("reason").GetString()!.Contains("invalid cell reference"),
            "one invalid threaded comment address reports that part unsupported instead of failing read_comments");

        string noPersons = Path.Combine(directory, "threads-no-persons.xlsx");
        File.Copy(path, noPersons);
        using (var zip = ZipFile.Open(noPersons, ZipArchiveMode.Update))
            zip.GetEntry("xl/persons/person.xml")!.Delete();
        var unresolved = Items(tools.ReadComments(noPersons, "Review")).EnumerateArray().Where(i => i.GetProperty("type").GetString() == "threaded_comment").ToArray();
        Check(unresolved.All(i => i.GetProperty("author").ValueKind == JsonValueKind.Null && i.GetProperty("authorStatus").GetString() == "persons_part_unreadable"),
            "a missing persons part leaves authors unresolved with an explicit status");
        Check(Hash(path) == before, "comment reads leave the source unchanged");
        return new { threadedItems = 5, legacyNotes = 3, omittedPlaceholders = 2 };
    }
}
