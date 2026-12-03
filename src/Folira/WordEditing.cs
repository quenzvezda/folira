using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Folira;

// Lower-case property names are intentional: the MCP input schema and JSON agree.
// Read-only fields from read_word runs (otherFormatting, unsupportedHyperlink) are not
// members, so the SDK's JSON binding skips them when a read run is passed back.
public record WordRun(string text, bool bold = false, bool italic = false, bool underline = false, string? hyperlink = null);

// Word block edits (replace/delete/insertBefore/insertAfter), inline run authoring and
// external hyperlink relationships. Every locator in one edit_word call addresses a
// block of the source revision; edits are validated together before any authoring.
public static partial class PackageWriter
{
    internal const int MaxRunsPerBlock = 1000;
    internal const int MaxHyperlinkLength = 2048;
    internal const string HyperlinkColor = "0563C1";
    static readonly string[] WordEditActions = ["replace", "delete", "insertBefore", "insertAfter"];

    static FoliraException InvalidWordInput(string message)
        => new("invalid_input", message, "Correct the structured request; no output was published.");

    static void ApplyWordEdits(Dictionary<string, byte[]> parts, XDocument rels, XElement body, WordEdit[] edits, WordAuthor author)
    {
        var original = body.Elements().Where(e => e.Name != W + "sectPr").ToArray();
        var targets = new int[edits.Length];
        var exclusive = new Dictionary<int, int>();
        int insertedBlocks = 0;
        for (int i = 0; i < edits.Length; i++)
        {
            var edit = edits[i] ?? throw InvalidWordInput($"Edit {i + 1} is missing.");
            targets[i] = TargetBlock(edit, i, original.Length);
            switch (edit.action)
            {
                case "replace":
                case "delete":
                    if (edit.action == "replace" && edit.replacement is null)
                        throw InvalidWordInput($"Edit {i + 1}: replace requires a replacement block.");
                    if (edit.action == "delete" && edit.replacement is not null)
                        throw InvalidWordInput($"Edit {i + 1}: delete does not take a replacement block.");
                    if (edit.blocks is not null)
                        throw InvalidWordInput($"Edit {i + 1}: blocks are only used by insertBefore/insertAfter.");
                    if (exclusive.TryGetValue(targets[i], out int earlier))
                        throw new FoliraException("conflicting_edits",
                            $"Edits {earlier + 1} and {i + 1} both replace or delete body block {targets[i] + 1}.",
                            "Use at most one replace or delete per block in one call; insertBefore/insertAfter may share its locator.");
                    exclusive[targets[i]] = i;
                    break;
                case "insertBefore":
                case "insertAfter":
                    if (edit.replacement is not null)
                        throw InvalidWordInput($"Edit {i + 1}: insertions take blocks, not a replacement.");
                    if (edit.blocks is not { Length: > 0 })
                        throw InvalidWordInput($"Edit {i + 1}: {edit.action} requires 1..1000 blocks.");
                    insertedBlocks += edit.blocks.Length;
                    if (insertedBlocks > 1000)
                        throw InvalidWordInput("At most 1000 blocks may be inserted per call.");
                    break;
                default:
                    throw InvalidWordInput($"Edit {i + 1}: action must be one of {string.Join(", ", WordEditActions)}.");
            }
        }
        int deleted = edits.Count(e => e.action == "delete");
        if (original.Length - deleted + insertedBlocks == 0)
            throw InvalidWordInput("Deleting every main-body block is refused; at least one block must remain.");

        var authored = edits.SelectMany(e => e.replacement is null ? e.blocks ?? [] : [e.replacement]).ToArray();
        if (authored.Any(b => b?.type is "title" or "heading"))
        {
            var styles = parts.ContainsKey("word/styles.xml") ? Get(parts, "word/styles.xml") : Doc(E(W, "styles"));
            foreach (var style in WordStyles("report").Root!.Elements())
                if (!styles.Root!.Elements(W + "style").Any(e => (string?)e.Attribute(W + "styleId") == (string?)style.Attribute(W + "styleId")))
                    styles.Root.Add(new XElement(style));
            Put(parts, "word/styles.xml", styles);
            AddRel(rels, "styles", "styles.xml");
            Content(parts, "word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
        }

        // Insertions are placed relative to the original anchor elements, so positions
        // never shift between edits. Several insertions on the same side of one anchor
        // keep request order. Replace/delete runs last and leaves insertions in place.
        var lastAfter = new Dictionary<XElement, XElement>();
        var exclusiveContent = new List<(XElement Anchor, XElement[] Content)>();
        for (int i = 0; i < edits.Length; i++)
        {
            var edit = edits[i];
            var anchor = original[targets[i]];
            var content = (edit.replacement is null ? edit.blocks ?? [] : [edit.replacement]).Select(author.Block).ToArray();
            switch (edit.action)
            {
                case "insertBefore":
                    anchor.AddBeforeSelf(content);
                    break;
                case "insertAfter":
                    (lastAfter.GetValueOrDefault(anchor) ?? anchor).AddAfterSelf(content);
                    lastAfter[anchor] = content[^1];
                    break;
                default:
                    exclusiveContent.Add((anchor, content));
                    break;
            }
        }
        foreach (var (anchor, content) in exclusiveContent)
        {
            if (content.Length == 0)
                anchor.Remove();
            else
                anchor.ReplaceWith(content);
        }
    }

    static int TargetBlock(WordEdit edit, int index, int blockCount)
    {
        var match = Regex.Match(edit.locator ?? "", @"^word/document\.xml#body/block/([1-9][0-9]{0,3})$");
        if (!match.Success)
            throw InvalidWordInput($"Edit {index + 1}: use an exact top-level locator returned by read_word (word/document.xml#body/block/N); table-cell and related-part locators are not editable.");
        int block = int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
        if (block > blockCount)
            throw InvalidWordInput($"Edit {index + 1}: block {block} is outside the {blockCount} main-body blocks of this revision; call read_word again for current locators.");
        return block - 1;
    }

    /// <summary>Validates an optional run list and returns its character count.</summary>
    static int ValidateRuns(WordBlock block)
    {
        if (block.runs is null)
            return 0;
        if (block.type is not ("title" or "heading" or "paragraph" or "bullet" or "numbered"))
            throw InvalidWordInput("runs are supported only on title, heading, paragraph, bullet and numbered blocks.");
        if (block.text is not null)
            throw InvalidWordInput("Supply either text or runs for one block, not both.");
        if (block.runs.Length is < 1 or > MaxRunsPerBlock)
            throw InvalidWordInput("A block accepts 1..1000 runs.");
        long characters = 0;
        foreach (var run in block.runs)
        {
            if (run is null || string.IsNullOrEmpty(run.text))
                throw InvalidWordInput("Each run requires non-empty text.");
            Text(run.text);
            characters += run.text.Length;
            if (run.hyperlink is not null && !IsAllowedHyperlink(run.hyperlink))
                throw InvalidWordInput("Hyperlinks must be absolute http, https or mailto URLs of at most 2048 characters without whitespace or control characters. Targets are written as relationships and never fetched.");
        }
        if (characters > 64000)
            throw InvalidWordInput("One block's combined run text exceeds 64000 characters.");
        return (int)characters;
    }

    internal static bool IsAllowedHyperlink(string? target)
    {
        if (string.IsNullOrEmpty(target) || target.Length > MaxHyperlinkLength || target.Any(c => c <= ' ' || c == '\u007f'))
            return false;
        if (!Uri.TryCreate(target, UriKind.Absolute, out var uri))
            return false;
        return uri.Scheme == "mailto" || uri.Scheme is "http" or "https" && uri.Host.Length > 0;
    }

    static XElement RunParagraph(WordRun[] runs, string? style, XDocument rels)
    {
        var paragraph = E(W, "p", style is null ? null : E(W, "pPr", E(W, "pStyle", Attr(W, "val", style))));
        XElement? link = null;
        string? linkTarget = null;
        foreach (var run in runs)
        {
            var element = FormattedRun(run);
            if (run.hyperlink is null)
            {
                link = null;
                paragraph.Add(element);
                continue;
            }
            // Adjacent runs with the same target share one hyperlink element.
            if (link is null || linkTarget != run.hyperlink)
            {
                link = E(W, "hyperlink", new XAttribute(R + "id", HyperlinkRelationship(rels, run.hyperlink)));
                linkTarget = run.hyperlink;
                paragraph.Add(link);
            }
            link.Add(element);
        }
        return paragraph;
    }

    static XElement FormattedRun(WordRun run)
    {
        bool link = run.hyperlink is not null;
        // Child order follows CT_RPr: b, i, color, u.
        var properties = E(W, "rPr",
            run.bold ? E(W, "b") : null,
            run.italic ? E(W, "i") : null,
            link ? E(W, "color", Attr(W, "val", HyperlinkColor)) : null,
            run.underline || link ? E(W, "u", Attr(W, "val", "single")) : null);
        var element = E(W, "r", properties.HasElements ? properties : null);
        var lines = run.text.Split('\n');
        for (int line = 0; line < lines.Length; line++)
        {
            if (line > 0)
                element.Add(E(W, "br"));
            var segments = lines[line].Split('\t');
            for (int segment = 0; segment < segments.Length; segment++)
            {
                if (segment > 0)
                    element.Add(E(W, "tab"));
                if (segments[segment].Length > 0)
                    element.Add(E(W, "t", new XAttribute(XNamespace.Xml + "space", "preserve"), segments[segment]));
            }
        }
        return element;
    }

    static string HyperlinkRelationship(XDocument rels, string target)
    {
        var found = rels.Root!.Elements().FirstOrDefault(e => (string?)e.Attribute("Type") == Relationship + "hyperlink"
            && (string?)e.Attribute("TargetMode") == "External" && (string?)e.Attribute("Target") == target);
        if (found is not null)
            return (string)found.Attribute("Id")!;
        string id;
        int i = 1;
        do
            id = "foliraLink" + i++;
        while (rels.Root.Elements().Any(e => (string?)e.Attribute("Id") == id));
        rels.Root.Add(E(P, "Relationship", new XAttribute("Id", id), new XAttribute("Type", Relationship + "hyperlink"),
            new XAttribute("Target", target), new XAttribute("TargetMode", "External")));
        return id;
    }

    /// <summary>
    /// The only external relationship accepted by the Word editing subset: a main-document
    /// hyperlink to an absolute http/https/mailto target. It is never fetched.
    /// </summary>
    static bool ExternalWordHyperlink(string relationshipsPart, XElement rel, bool workbook)
        => !workbook && relationshipsPart == "word/_rels/document.xml.rels" && rel.Name == P + "Relationship"
            && (string?)rel.Attribute("Type") == Relationship + "hyperlink"
            && (string?)rel.Attribute("TargetMode") == "External"
            && IsAllowedHyperlink((string?)rel.Attribute("Target"));

    static void ValidateWordHyperlinks(XDocument document, XDocument rels)
    {
        foreach (var link in document.Descendants(W + "hyperlink"))
        {
            if (link.Attribute(W + "anchor") is not null || link.Attribute(W + "docLocation") is not null)
                Refuse("Bookmark/document-location hyperlinks are outside editing support.");
            string? id = (string?)link.Attribute(R + "id");
            if (id is null || !rels.Root!.Elements().Any(r => (string?)r.Attribute("Id") == id && ExternalWordHyperlink("word/_rels/document.xml.rels", r, false)))
                Refuse("Hyperlinks require a supported external http/https/mailto relationship.");
        }
    }

    // Replaced or deleted hyperlink runs leave their relationship unused.
    static void PruneWordHyperlinks(XDocument document, XDocument rels)
    {
        var used = document.Descendants().Attributes(R + "id").Select(a => a.Value).ToHashSet(StringComparer.Ordinal);
        rels.Root!.Elements()
            .Where(r => (string?)r.Attribute("Type") == Relationship + "hyperlink" && !used.Contains((string?)r.Attribute("Id") ?? ""))
            .Remove();
    }
}
