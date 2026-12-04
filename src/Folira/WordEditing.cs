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
    static readonly string[] WordEditActions = AllowedValueSets.Values(new WordEditActionsAttribute());

    // Word text may also hold page (\f) and column (U+000E) breaks, which read_word reports
    // for w:br of those types; other control characters are refused like everywhere else.
    static void WordText(string? text) => Text(text?.Replace(WordMarkup.PageBreak, ' ').Replace(WordMarkup.ColumnBreak, ' '));

    static FoliraException InvalidWordInput(string message)
        => new("invalid_input", message, "Correct the structured request; no output was published.");

    // A resolved edit locator: a block (top level or inside a table cell) or a whole cell.
    sealed record WordTarget(XElement Element, bool Cell, string Locator);

    static readonly Regex WordLocator = new(@"^word/document\.xml#body/block/([1-9][0-9]{0,3})((?:/row/[1-9][0-9]{0,3}/cell/[1-9][0-9]{0,2}(?:/block/[1-9][0-9]{0,3})?){0,8})$", RegexOptions.CultureInvariant);
    static readonly string[] CellBlockTypes = ["title", "heading", "paragraph", "bullet", "numbered"];

    static IEnumerable<XElement> CellBlocks(XElement cell) => cell.Elements().Where(e => e.Name != W + "tcPr");

    static bool MergedContinuation(XElement cell)
        => cell.Element(W + "tcPr")?.Element(W + "vMerge") is { } merge && (string?)merge.Attribute(W + "val") is null or "continue";

    static void ApplyWordEdits(Dictionary<string, byte[]> parts, XDocument rels, XElement body, WordEdit[] edits, WordAuthor author)
    {
        var original = body.Elements().Where(e => e.Name != W + "sectPr").ToArray();
        var targets = new WordTarget[edits.Length];
        var exclusive = new Dictionary<XElement, int>();
        int insertedBlocks = 0, topLevelDeleted = 0, topLevelInserted = 0;
        for (int i = 0; i < edits.Length; i++)
        {
            var edit = edits[i] ?? throw InvalidWordInput($"Edit {i + 1} is missing.");
            var target = targets[i] = ResolveTarget(original, edit.locator, i);
            bool nested = target.Cell || target.Element.Parent != body;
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
                    if (target.Cell && edit.action == "delete")
                        throw InvalidWordInput($"Edit {i + 1}: a table cell cannot be deleted; replace its text or delete blocks inside it (a cell keeps at least one paragraph).");
                    if (exclusive.TryGetValue(target.Element, out int earlier))
                        throw new FoliraException("conflicting_edits",
                            $"Edits {earlier + 1} and {i + 1} both replace or delete {target.Locator}.",
                            "Use at most one replace or delete per block in one call; insertBefore/insertAfter may share its locator.");
                    exclusive[target.Element] = i;
                    if (edit.action == "delete" && !nested)
                        topLevelDeleted++;
                    break;
                case "insertBefore":
                case "insertAfter":
                    if (target.Cell)
                        throw InvalidWordInput($"Edit {i + 1}: insert relative to a block inside the cell (.../cell/C/block/K), not the cell itself.");
                    if (edit.replacement is not null)
                        throw InvalidWordInput($"Edit {i + 1}: insertions take blocks, not a replacement.");
                    if (edit.blocks is not { Length: > 0 })
                        throw InvalidWordInput($"Edit {i + 1}: {edit.action} requires 1..1000 blocks.");
                    insertedBlocks += edit.blocks.Length;
                    if (insertedBlocks > 1000)
                        throw InvalidWordInput("At most 1000 blocks may be inserted per call.");
                    if (!nested)
                        topLevelInserted += edit.blocks.Length;
                    break;
                default:
                    throw InvalidWordInput($"Edit {i + 1}: action must be one of {string.Join(", ", WordEditActions)}.");
            }
            if (nested && (edit.replacement is null ? edit.blocks ?? [] : [edit.replacement]).Any(b => b is not null && !CellBlockTypes.Contains(b.type)))
                throw InvalidWordInput($"Edit {i + 1}: inside table cells only title, heading, paragraph, bullet and numbered blocks are written; tables and images are not inserted into cells.");
            if (nested && (target.Cell ? target.Element : target.Element.Ancestors(W + "tc").First()) is var cell && MergedContinuation(cell))
                throw new FoliraException("unsupported_edit", $"{target.Locator}: the cell continues a vertical merge; Word shows the content of the merge's first cell instead.", "Edit the first cell of the merged range.");
        }
        // Content inside a replaced or deleted block or a replaced cell cannot be edited separately.
        foreach (var (element, i) in exclusive)
            for (int j = 0; j < targets.Length; j++)
                if (j != i && targets[j].Element.Ancestors().Contains(element))
                    throw new FoliraException("conflicting_edits", $"Edit {j + 1} addresses content inside {targets[i].Locator}, which edit {i + 1} replaces or deletes.", "Edit either the containing block or the content inside it, not both.");
        if (original.Length - topLevelDeleted + topLevelInserted == 0)
            throw InvalidWordInput("Deleting every main-body block is refused; at least one block must remain.");

        var guard = new WordEditGuard(body, targets.SelectMany(t => t.Cell ? CellBlocks(t.Element) : [t.Element]));
        for (int i = 0; i < edits.Length; i++)
        {
            var target = targets[i];
            switch (edits[i].action)
            {
                case "insertBefore":
                case "insertAfter":
                    guard.CheckInsertion(target.Element, edits[i].action == "insertBefore", target.Locator);
                    break;
                default:
                    foreach (var block in target.Cell ? CellBlocks(target.Element) : [target.Element])
                        guard.CheckRemoval(block, target.Locator);
                    break;
            }
        }

        var authored = edits.SelectMany(e => e.replacement is null ? e.blocks ?? [] : [e.replacement]).ToArray();
        if (authored.Any(b => b?.type is "title" or "heading"))
            author.StyleIds = MergeWordStyles(parts, rels, "report");

        // Insertions are placed relative to the original anchor elements, so positions
        // never shift between edits. Several insertions on the same side of one anchor
        // keep request order. Replace/delete runs last and leaves insertions in place.
        var lastAfter = new Dictionary<XElement, XElement>();
        var exclusiveContent = new List<(WordTarget Target, XElement[] Content)>();
        var touchedCells = new HashSet<XElement>();
        for (int i = 0; i < edits.Length; i++)
        {
            var edit = edits[i];
            var target = targets[i];
            var anchor = target.Element;
            var content = (edit.replacement is null ? edit.blocks ?? [] : [edit.replacement]).Select(author.Block).ToArray();
            if (target.Cell)
                touchedCells.Add(anchor);
            else if (anchor.Parent?.Name == W + "tc")
                touchedCells.Add(anchor.Parent);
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
                    exclusiveContent.Add((target, content));
                    break;
            }
        }
        foreach (var (target, content) in exclusiveContent)
        {
            var anchor = target.Element;
            if (target.Cell)
            {
                // A plain paragraph keeps the cell's paragraph properties (style, alignment).
                var properties = CellBlocks(anchor).FirstOrDefault(b => b.Name == W + "p")?.Element(W + "pPr");
                if (properties is not null && content[0].Name == W + "p" && content[0].Element(W + "pPr") is null)
                    content[0].AddFirst(new XElement(properties));
                CellBlocks(anchor).Remove();
                anchor.Add(content);
            }
            else if (content.Length == 0)
                anchor.Remove();
            else
                anchor.ReplaceWith(content);
        }
        foreach (var cell in touchedCells)
            if (CellBlocks(cell).LastOrDefault()?.Name != W + "p")
                throw InvalidWordInput("A table cell must keep at least one paragraph and end with a paragraph; the requested edits would leave a cell without one.");
    }

    /// <summary>
    /// Adds the preset paragraph styles a document lacks and maps each preset id to the
    /// document's style for it. A style is matched by its name (case-insensitive, so the
    /// built-in "heading 1" of a German document saved as "berschrift1" is found), then by
    /// id; the preset Normal also matches the document's default paragraph style. Added
    /// styles never become a second default and are based on the document's own Normal.
    /// </summary>
    static Dictionary<string, string> MergeWordStyles(Dictionary<string, byte[]> parts, XDocument rels, string preset)
    {
        var styles = parts.ContainsKey("word/styles.xml") ? Get(parts, "word/styles.xml") : Doc(E(W, "styles"));
        static bool Default(XElement style) => (string?)style.Attribute(W + "default") is "1" or "true" or "on";
        var paragraphStyles = styles.Root!.Elements(W + "style").Where(s => ((string?)s.Attribute(W + "type") ?? "paragraph") == "paragraph").ToList();
        bool hasDefault = paragraphStyles.Any(Default);
        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var style in WordStyles(preset).Root!.Elements())
        {
            string id = (string)style.Attribute(W + "styleId")!;
            string name = (string)style.Element(W + "name")!.Attribute(W + "val")!;
            var existing = paragraphStyles.FirstOrDefault(s => string.Equals((string?)s.Element(W + "name")?.Attribute(W + "val"), name, StringComparison.OrdinalIgnoreCase))
                ?? paragraphStyles.FirstOrDefault(s => (string?)s.Attribute(W + "styleId") == id)
                ?? (Default(style) ? paragraphStyles.FirstOrDefault(Default) : null);
            if (existing is not null)
            {
                map[id] = (string?)existing.Attribute(W + "styleId") ?? id;
                continue;
            }
            // A character or table style may already use the id.
            string newId = id;
            for (int i = 1; styles.Root.Elements(W + "style").Any(s => (string?)s.Attribute(W + "styleId") == newId); i++)
                newId = id + "Folira" + i;
            var copy = new XElement(style);
            copy.SetAttributeValue(W + "styleId", newId);
            if (hasDefault)
                copy.Attribute(W + "default")?.Remove();
            foreach (var reference in copy.Elements(W + "basedOn").Concat(copy.Elements(W + "next")))
                if (map.TryGetValue((string)reference.Attribute(W + "val")!, out var mapped))
                    reference.SetAttributeValue(W + "val", mapped);
            styles.Root.Add(copy);
            paragraphStyles.Add(copy);
            hasDefault |= Default(copy);
            map[id] = newId;
        }
        Put(parts, "word/styles.xml", styles);
        AddRel(rels, "styles", "styles.xml");
        Content(parts, "word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
        return map;
    }

    // Pairs of tables with no block between them, at any depth. Word joins such tables into one.
    static IEnumerable<(XElement, XElement)> AdjacentTables(XElement body)
        => body.Descendants(W + "tbl").Select(t => (t, t.ElementsAfterSelf().FirstOrDefault())).Where(p => p.Item2?.Name == W + "tbl").Select(p => (p.t, p.Item2!));

    static void RefuseNewAdjacentTables(XElement body, HashSet<(XElement, XElement)> before)
    {
        if (AdjacentTables(body).Any(p => !before.Contains(p)))
            throw new FoliraException("unsupported_edit", "The request would place two tables directly next to each other (by inserting a table beside a table or deleting the paragraph between two tables); Word merges adjacent tables into one.",
                "Keep a paragraph between the tables, for example by inserting a paragraph block between them; no output was published.");
    }

    static WordTarget ResolveTarget(XElement[] topLevel, string? locator, int index)
    {
        var match = WordLocator.Match(locator ?? "");
        if (!match.Success)
            throw InvalidWordInput($"Edit {index + 1}: use an exact main-body locator returned by read_word: word/document.xml#body/block/N, or inside tables .../row/R/cell/C (whole cell) or .../row/R/cell/C/block/K; related-part locators are not editable.");
        string Outside(string what) => $"Edit {index + 1}: {what} of {locator} is outside this revision; call read_word again for current locators.";
        int block = int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
        if (block > topLevel.Length)
            throw InvalidWordInput($"Edit {index + 1}: block {block} is outside the {topLevel.Length} main-body blocks of this revision; call read_word again for current locators.");
        var current = topLevel[block - 1];
        var steps = Regex.Matches(match.Groups[2].Value, @"/row/([0-9]+)/cell/([0-9]+)(?:/block/([0-9]+))?");
        for (int s = 0; s < steps.Count; s++)
        {
            int Number(int group) => int.Parse(steps[s].Groups[group].Value, CultureInfo.InvariantCulture);
            if (current.Name != W + "tbl")
                throw InvalidWordInput($"Edit {index + 1}: {locator} addresses rows of a block that is not a table.");
            var row = current.Elements(W + "tr").ElementAtOrDefault(Number(1) - 1) ?? throw InvalidWordInput(Outside("the row"));
            var cell = row.Elements(W + "tc").ElementAtOrDefault(Number(2) - 1) ?? throw InvalidWordInput(Outside("the cell"));
            if (!steps[s].Groups[3].Success)
            {
                if (s != steps.Count - 1)
                    throw InvalidWordInput($"Edit {index + 1}: {locator} continues past a cell without naming a block inside it.");
                return new(cell, true, locator!);
            }
            current = CellBlocks(cell).ElementAtOrDefault(Number(3) - 1) ?? throw InvalidWordInput(Outside("the cell block"));
        }
        return new(current, false, locator!);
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
            WordText(run.text);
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
        foreach (var (lineBreak, line) in WordMarkup.Lines(run.text))
        {
            element.Add(lineBreak);
            var segments = line.Split('\t');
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

    // Replaced or deleted hyperlink runs leave their relationship unused.
    static void PruneWordHyperlinks(XDocument document, XDocument rels)
    {
        var used = document.Descendants().Attributes(R + "id").Select(a => a.Value).ToHashSet(StringComparer.Ordinal);
        rels.Root!.Elements()
            .Where(r => (string?)r.Attribute("Type") == Relationship + "hyperlink" && !used.Contains((string?)r.Attribute("Id") ?? ""))
            .Remove();
    }
}
