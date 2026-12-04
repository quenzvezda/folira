using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Opt-in read-only view of tracked changes in read_word paragraphs: each insertion,
// deletion, move and formatting change with author, date and locator, plus the paragraph
// text with every change accepted and with every change rejected. Editing a block with
// revisions stays refused; this view only reports them.
public sealed partial class WordReader
{
    internal const int MaxRevisionsPerParagraph = 1000;

    /// <summary>Adds a revision view to paragraphs/headings that contain tracked changes.</summary>
    public bool IncludeRevisions { get; init; }

    static readonly Dictionary<string, string> ContentRevisions = new(StringComparer.Ordinal)
    {
        ["ins"] = "insertion",
        ["del"] = "deletion",
        ["moveFrom"] = "moveFrom",
        ["moveTo"] = "moveTo",
    };

    object WithRevisions(object block, XElement paragraph, string locator)
    {
        var revisions = new List<Dictionary<string, object?>>();
        var accepted = new StringBuilder();
        var original = new StringBuilder();
        var seen = new Dictionary<XElement, Dictionary<string, object?>>();
        Dictionary<string, object?> Entry(XElement revision, string type)
        {
            if (seen.TryGetValue(revision, out var entry))
                return entry;
            if (revisions.Count >= MaxRevisionsPerParagraph)
                throw Unsupported("One paragraph has more than 1000 tracked revisions.");
            entry = new()
            {
                ["locator"] = locator + "/revision/" + (revisions.Count + 1),
                ["type"] = type,
                ["id"] = (string?)revision.Attribute(W + "id"),
                ["author"] = (string?)revision.Attribute(W + "author"),
                ["date"] = (string?)revision.Attribute(W + "date"),
            };
            revisions.Add(seen[revision] = entry);
            return entry;
        }
        // Paragraph-level changes: the paragraph mark itself and paragraph properties.
        var mark = paragraph.Element(W + "pPr")?.Element(W + "rPr");
        foreach (var change in mark?.Elements().Where(e => e.Name.Namespace == W && ContentRevisions.ContainsKey(e.Name.LocalName)) ?? [])
            Entry(change, "paragraphMark" + char.ToUpperInvariant(ContentRevisions[change.Name.LocalName][0]) + ContentRevisions[change.Name.LocalName][1..]);
        if (paragraph.Element(W + "pPr")?.Element(W + "pPrChange") is { } paragraphChange)
            Entry(paragraphChange, "paragraphPropertiesChange");
        foreach (var e in paragraph.Descendants())
        {
            if (e.Name.Namespace != W || e.Ancestors().TakeWhile(a => a != paragraph).Any(a => a.Name == W + "pPr" || a.Name == WordMarkup.Mc + "Fallback"))
                continue;
            if (e.Name == W + "rPrChange" && e.Parent?.Parent?.Name == W + "r")
            {
                var entry = Entry(e, "formatChange");
                entry["text"] = (string?)entry.GetValueOrDefault("text") + RunText(e.Parent.Parent);
                continue;
            }
            bool inRun = e.Parent?.Name == W + "r";
            string? chars = e.Name.LocalName switch
            {
                "t" or "delText" => e.Value,
                "tab" when inRun => "\t",
                "br" or "cr" when inRun => WordMarkup.BreakText(e),
                _ => null,
            };
            if (chars is null)
                continue;
            var revision = e.Ancestors().TakeWhile(a => a != paragraph).FirstOrDefault(a => a.Name.Namespace == W && ContentRevisions.ContainsKey(a.Name.LocalName));
            string? kind = revision?.Name.LocalName;
            if (revision is not null)
            {
                var entry = Entry(revision, ContentRevisions[kind!]);
                bool removed = kind is "del" or "moveFrom";
                entry.TryAdd("offset", removed ? original.Length : accepted.Length);
                entry.TryAdd("offsetIn", removed ? "originalText" : "acceptedText");
                entry["text"] = (string?)entry.GetValueOrDefault("text") + chars;
            }
            if (kind is not ("del" or "moveFrom"))
                accepted.Append(chars);
            if (kind is not ("ins" or "moveTo"))
                original.Append(chars);
            if (accepted.Length > 64000 || original.Length > 64000)
                throw Unsupported("Selected paragraph text exceeds 64000 characters.");
        }
        if (revisions.Count == 0)
            return block;
        var node = JsonSerializer.SerializeToNode(block)!.AsObject();
        node["revisions"] = JsonSerializer.SerializeToNode(revisions);
        node["acceptedText"] = accepted.ToString();
        node["originalText"] = original.ToString();
        return node;
    }
}
