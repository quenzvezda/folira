using System.Xml.Linq;

namespace Folira;

// WordprocessingML vocabulary shared by the edit guard, text splicing and the reader.
internal static class WordMarkup
{
    static readonly XNamespace W = ReadingPackage.W;
    internal static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    internal const string GoBack = "_GoBack";

    // Tracked-revision markup (content, paragraph-mark, property and table revisions).
    internal static readonly HashSet<string> Revisions = new(StringComparer.Ordinal)
    {
        "ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblPrExChange",
        "trPrChange", "tcPrChange", "tblGridChange", "numberingChange", "cellIns", "cellDel", "cellMerge",
    };

    // Start/end markers whose ids pair across arbitrary content.
    static readonly Dictionary<string, (string Kind, bool Start)> RangeMarkers = new(StringComparer.Ordinal)
    {
        ["bookmarkStart"] = ("bookmark", true),
        ["bookmarkEnd"] = ("bookmark", false),
        ["commentRangeStart"] = ("comment", true),
        ["commentRangeEnd"] = ("comment", false),
        ["permStart"] = ("permission", true),
        ["permEnd"] = ("permission", false),
        ["moveFromRangeStart"] = ("move", true),
        ["moveFromRangeEnd"] = ("move", false),
        ["moveToRangeStart"] = ("move", true),
        ["moveToRangeEnd"] = ("move", false),
        ["customXmlInsRangeStart"] = ("customXml revision", true),
        ["customXmlInsRangeEnd"] = ("customXml revision", false),
        ["customXmlDelRangeStart"] = ("customXml revision", true),
        ["customXmlDelRangeEnd"] = ("customXml revision", false),
        ["customXmlMoveFromRangeStart"] = ("customXml revision", true),
        ["customXmlMoveFromRangeEnd"] = ("customXml revision", false),
        ["customXmlMoveToRangeStart"] = ("customXml revision", true),
        ["customXmlMoveToRangeEnd"] = ("customXml revision", false),
    };

    internal static (string Kind, bool Start)? Range(XElement e)
        => e.Name.Namespace == W && RangeMarkers.TryGetValue(e.Name.LocalName, out var marker) ? marker : null;

    // Range key: move start/end elements of both directions share the w:id space of one move.
    internal static (string Kind, string Name, string Id) RangeKey(XElement e)
    {
        var (kind, _) = Range(e)!.Value;
        string name = e.Name.LocalName;
        string side = name.StartsWith("moveFrom", StringComparison.Ordinal) || name.StartsWith("customXmlMoveFrom", StringComparison.Ordinal) ? "from"
            : name.StartsWith("moveTo", StringComparison.Ordinal) || name.StartsWith("customXmlMoveTo", StringComparison.Ordinal) ? "to"
            : name.StartsWith("customXmlIns", StringComparison.Ordinal) ? "ins" : name.StartsWith("customXmlDel", StringComparison.Ordinal) ? "del" : "";
        return (kind, side, (string?)e.Attribute(W + "id") ?? "");
    }

    /// <summary>Duplicate (mc:Fallback) or separate-story (text box) content below <paramref name="root"/>.</summary>
    internal static bool OutsideStory(XElement e, XElement root)
    {
        for (var a = e.Parent; a is not null && a != root; a = a.Parent)
            if (a.Name == Mc + "Fallback" || a.Name == W + "txbxContent")
                return true;
        return false;
    }

    internal static bool Inside(XElement e, XElement root, params XName[] names)
    {
        for (var a = e.Parent; a is not null && a != root; a = a.Parent)
            if (names.Contains(a.Name))
                return true;
        return false;
    }

    // Namespaces of WordprocessingML text markup that an edit may discard with its block.
    // Drawing content (inside w:drawing, w:pict or mc:AlternateContent) is self-contained
    // and may use any namespace; WordprocessingML markers inside it are still inspected.
    internal static bool KnownTextNamespace(XNamespace ns)
        => ns == W || ns == Mc || ns.NamespaceName == "http://schemas.openxmlformats.org/officeDocument/2006/math"
            || ns.NamespaceName.StartsWith("http://schemas.microsoft.com/office/word/20", StringComparison.Ordinal);

    internal static bool InDrawing(XElement e, XElement root)
        => Inside(e, root, W + "drawing", W + "pict", Mc + "AlternateContent");

    // Extracted text of breaks, as in Word's own Range.Text: a line break (w:cr, or w:br
    // without a type or of type textWrapping) is "\n", a page break "\f" and a column
    // break U+000E. edit_word writes the same characters back as the same breaks.
    internal const char PageBreak = '\f', ColumnBreak = '\u000E';

    internal static string BreakText(XElement e)
        => e.Name == W + "br" ? (string?)e.Attribute(W + "type") switch { "page" => "\f", "column" => "\u000E", _ => "\n" } : "\n";

    /// <summary>Line pieces of authored text with the break element that precedes each piece (null for the first).</summary>
    internal static IEnumerable<(XElement? Break, string Text)> Lines(string text)
    {
        XElement? pending = null;
        int start = 0;
        for (int i = 0; i < text.Length; i++)
        {
            string? type = text[i] switch { '\n' => "", PageBreak => "page", ColumnBreak => "column", _ => null };
            if (type is null)
                continue;
            yield return (pending, text[start..i]);
            pending = new XElement(W + "br", type.Length > 0 ? new XAttribute(W + "type", type) : null);
            start = i + 1;
        }
        yield return (pending, text[start..]);
    }

    /// <summary>A paragraph whose own mark is a tracked deletion merges with the next paragraph.</summary>
    internal static bool MarkRevision(XElement? paragraph)
        => paragraph?.Name == W + "p" && paragraph.Element(W + "pPr")?.Element(W + "rPr")?.Elements()
            .Any(e => e.Name == W + "del" || e.Name == W + "moveFrom" || e.Name == W + "ins" || e.Name == W + "moveTo") == true;
}

// Decides whether a block can be removed or an insertion point used without corrupting
// or changing the meaning of content outside the edit: fields, bookmarks, comment and
// permission ranges that span the block or boundary, anchors of notes and comments,
// tracked revisions, content controls and section breaks.
internal sealed class WordEditGuard
{
    static readonly XNamespace W = ReadingPackage.W;
    readonly XElement story;
    readonly Dictionary<XElement, (int Start, int End)> spans = [];
    readonly List<(int At, int Delta)> fieldChars = [];
    readonly List<(string Kind, int Start, int End)> ranges = [];
    readonly HashSet<string> goBack = new(StringComparer.Ordinal);

    public WordEditGuard(XElement story, IEnumerable<XElement> targets)
    {
        this.story = story;
        var wanted = targets.ToHashSet();
        var open = new Dictionary<(string, string, string), int>();
        int ordinal = 0;
        foreach (var e in story.DescendantsAndSelf())
        {
            ordinal++;
            if (wanted.Contains(e))
                spans[e] = (ordinal, ordinal + e.Descendants().Count());
            if (e.Name.Namespace != W || WordMarkup.OutsideStory(e, story))
                continue;
            if (e.Name == W + "fldChar")
            {
                string? type = (string?)e.Attribute(W + "fldCharType");
                if (type is "begin" or "end")
                    fieldChars.Add((ordinal, type == "begin" ? 1 : -1));
                continue;
            }
            if (WordMarkup.Range(e) is not { } marker)
                continue;
            var key = WordMarkup.RangeKey(e);
            if (marker.Kind == "bookmark" && marker.Start && (string?)e.Attribute(W + "name") == WordMarkup.GoBack)
                goBack.Add(key.Id);
            if (marker.Kind == "bookmark" && goBack.Contains(key.Id))
                continue;
            if (marker.Start)
                open[key] = ordinal;
            else if (open.Remove(key, out int start))
                ranges.Add((marker.Kind, start, ordinal));
            else
                ranges.Add((marker.Kind, int.MinValue, ordinal)); // end without start: open from the beginning
        }
        foreach (var (key, start) in open)
            ranges.Add((key.Item1, start, int.MaxValue)); // start without end: open to the end
    }

    int FieldDepth(double point) => fieldChars.Where(f => f.At < point).Sum(f => f.Delta);

    string? OpenRange(double point)
    {
        var range = ranges.FirstOrDefault(r => r.Start < point && r.End > point);
        return range.Kind is null ? null : range.Kind == "comment" ? "a comment range" : "a " + range.Kind + " range";
    }

    static FoliraException Refusal(string locator, string reason)
        => new("unsupported_edit", $"{locator}: {reason}", "Choose a block outside the structure, edit it in Word, or copy the document unchanged; no output was published.");

    /// <summary>Refuses replacing or deleting <paramref name="block"/>.</summary>
    public void CheckRemoval(XElement block, string locator)
    {
        if (block.Name != W + "p" && block.Name != W + "tbl")
            throw Refusal(locator, $"only paragraphs and tables can be replaced or deleted; this block is {block.Name.LocalName}.");
        if (ContentProblem(block) is { } problem)
            throw Refusal(locator, problem);
        var (start, end) = spans[block];
        if (FieldDepth(start - 0.5) != 0)
            throw Refusal(locator, "the block lies inside a field that spans several blocks (for example a table of contents); changing it would be overwritten or corrupt the field.");
        int depth = 0;
        foreach (var (at, delta) in fieldChars.Where(f => f.At >= start && f.At <= end))
            if ((depth += delta) < 0)
                break;
        if (depth != 0)
            throw Refusal(locator, "a field starts or ends inside this block and continues outside it.");
        if (ranges.FirstOrDefault(r => r.Start < start && r.End > end) is { Kind: not null } spanning)
            throw Refusal(locator, $"the block lies inside a {spanning.Kind} range that spans several blocks.");
        if (WordMarkup.MarkRevision(block.ElementsBeforeSelf().LastOrDefault()))
            throw Refusal(locator, "the preceding paragraph mark is a tracked revision that joins it to this block.");
    }

    /// <summary>Refuses inserting blocks immediately before or after <paramref name="anchor"/>.</summary>
    public void CheckInsertion(XElement anchor, bool before, string locator)
    {
        var (start, end) = spans[anchor];
        double point = before ? start - 0.5 : end + 0.5;
        if (FieldDepth(point) != 0)
            throw Refusal(locator, "the insertion point lies inside a field that spans several blocks (for example a table of contents).");
        if (OpenRange(point) is { } range)
            throw Refusal(locator, $"the insertion point lies inside {range} that spans several blocks; new content would silently join it.");
        if (WordMarkup.MarkRevision(before ? anchor.ElementsBeforeSelf().LastOrDefault() : anchor))
            throw Refusal(locator, "the paragraph before the insertion point has a tracked paragraph-mark revision.");
    }

    /// <summary>Content of a block that an edit cannot discard safely, or null.</summary>
    string? ContentProblem(XElement block)
    {
        foreach (var e in block.DescendantsAndSelf())
        {
            if (e.Name.Namespace != W)
            {
                if (!WordMarkup.KnownTextNamespace(e.Name.Namespace) && !WordMarkup.InDrawing(e, block))
                    return $"it contains unrecognised markup ({e.Name.NamespaceName} {e.Name.LocalName}).";
                continue;
            }
            string name = e.Name.LocalName;
            if (WordMarkup.Revisions.Contains(name))
                return "it contains tracked revisions; accept or reject them in Word first.";
            if (WordMarkup.Range(e) is { } marker)
            {
                if (marker.Kind == "bookmark" && goBack.Contains((string?)e.Attribute(W + "id") ?? ""))
                    continue;
                return marker.Kind switch
                {
                    "bookmark" => "it holds a bookmark that fields, hyperlinks or a table of contents may reference.",
                    "comment" => "it anchors a comment range.",
                    _ => $"it holds a {marker.Kind} range marker.",
                };
            }
            string? problem = name switch
            {
                "footnoteReference" or "endnoteReference" => "it anchors a footnote or endnote.",
                "commentReference" => "it anchors a comment.",
                "sdt" => "it contains a content control.",
                "customXml" => "it contains custom XML markup.",
                "object" or "control" or "subDoc" or "altChunk" => "it contains an embedded object, control or imported content.",
                "sectPr" => "it carries a section break; deleting or replacing it would merge sections.",
                _ => null,
            };
            if (problem is not null)
                return problem;
        }
        return null;
    }
}
