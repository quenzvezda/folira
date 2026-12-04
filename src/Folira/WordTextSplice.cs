using System.Xml.Linq;

namespace Folira;

// In-place text replacement inside Word paragraphs. The paragraph is never rebuilt:
// matched characters are removed from the runs that hold them and the replacement is
// written into the run where the match starts, so paragraph properties, images, other
// runs and their formatting stay as they were. A match is spliced only when all of its
// characters share one plain run container (the paragraph or one hyperlink) and nothing
// structural lies between them; otherwise it is reported with the reason.
internal static class WordTextSplice
{
    static readonly XNamespace W = ReadingPackage.W;

    /// <summary>One paragraph eligible for matching; Problem, when set, makes every match in it unsafe.</summary>
    internal sealed record Paragraph(string Locator, string Area, XElement Element, XElement Story, string? Problem = null);

    /// <summary>A match in a paragraph's extracted text; Problem is null when it can be spliced.</summary>
    internal sealed record Match(Paragraph Paragraph, int Offset, int Length, string Text, string? Problem);

    // One character of extracted text: the element that holds it and its offset there.
    sealed record Atom(XElement Element, int Offset, int Token, XElement? Context, string? Problem);

    // Document-order content of a paragraph: characters, inert markers and barriers.
    sealed record Token(XElement Element, string? Barrier);

    sealed class Model
    {
        public readonly List<Atom> Atoms = [];
        public readonly List<Token> Tokens = [];
        public string Text = "";
        public string? ParagraphProblem;
    }

    static readonly HashSet<string> RunContent = new(StringComparer.Ordinal) { "t", "tab", "br", "cr" };
    static readonly HashSet<string> InertRunChildren = new(StringComparer.Ordinal) { "rPr", "lastRenderedPageBreak" };

    /// <summary>
    /// Paragraphs of a story in read_word order, descending into table cells. With
    /// <paramref name="controls"/>, paragraphs inside block-level content controls and custom
    /// XML are included under the control's locator so their matches are reported as unsafe.
    /// </summary>
    internal static IEnumerable<Paragraph> Paragraphs(IEnumerable<XElement> blocks, string prefix, string area, XElement story, int depth = 0, bool controls = false)
    {
        int index = 0;
        foreach (var block in blocks)
        {
            string locator = prefix + ++index;
            if (block.Name == W + "p")
                yield return new(locator, area, block, story);
            if (controls && (block.Name == W + "sdt" || block.Name == W + "customXml"))
            {
                string problem = block.Name == W + "sdt" ? "inside a content control" : "inside custom XML markup";
                foreach (var p in block.Descendants(W + "p").Where(p => !p.Ancestors().TakeWhile(a => a != block).Any(a => a.Name == W + "p")))
                    yield return new(locator, area, p, story, problem);
            }
            if (block.Name != W + "tbl" || depth >= 8)
                continue;
            int row = 0;
            foreach (var tr in block.Elements(W + "tr"))
            {
                row++;
                int cell = 0;
                foreach (var tc in tr.Elements(W + "tc"))
                {
                    cell++;
                    foreach (var nested in Paragraphs(tc.Elements().Where(e => e.Name != W + "tcPr"), $"{locator}/row/{row}/cell/{cell}/block/", area, story, depth + 1, controls))
                        yield return nested;
                }
            }
        }
    }

    /// <summary>Text elements of a story that lie inside complex fields (instruction or result).</summary>
    internal static HashSet<XElement> FieldText(XElement story)
    {
        var inside = new HashSet<XElement>();
        int depth = 0;
        foreach (var e in story.Descendants())
        {
            if (e.Name.Namespace != W || WordMarkup.OutsideStory(e, story))
                continue;
            if (e.Name == W + "fldChar")
            {
                string? type = (string?)e.Attribute(W + "fldCharType");
                depth = type == "begin" ? depth + 1 : type == "end" ? Math.Max(0, depth - 1) : depth;
            }
            else if (depth > 0 && RunContent.Contains(e.Name.LocalName))
                inside.Add(e);
        }
        return inside;
    }

    static Model Build(XElement paragraph, HashSet<XElement> fieldText)
    {
        var model = new Model();
        var text = new System.Text.StringBuilder();
        if (paragraph.Descendants().Any(e => e.Name.Namespace == W && WordMarkup.Revisions.Contains(e.Name.LocalName) && !WordMarkup.OutsideStory(e, paragraph)))
            model.ParagraphProblem = "the paragraph contains tracked revisions";
        foreach (var e in paragraph.Descendants())
        {
            if (Skipped(e, paragraph))
                continue;
            if (e.Name.Namespace != W)
            {
                // Shapes (mc:AlternateContent), equations and other foreign content are objects
                // in the text flow even when they contribute no extracted text.
                if (e.Parent?.Name.Namespace == W && e.Parent.Name.LocalName is not ("rPr" or "sdtPr" or "sdtEndPr"))
                    model.Tokens.Add(new(e, e.Name == WordMarkup.Mc + "AlternateContent" ? "a drawing or object"
                        : e.Name.NamespaceName == "http://schemas.openxmlformats.org/officeDocument/2006/math" ? "an equation" : "inline " + e.Name.LocalName + " markup"));
                continue;
            }
            string name = e.Name.LocalName;
            bool inRun = e.Parent?.Name == W + "r";
            if (name == "t" || inRun && name is "tab" or "br" or "cr")
            {
                var (context, problem) = Container(e, paragraph);
                if (problem is null && fieldText.Contains(e))
                    problem = "inside a field; updating the field would discard the change";
                if (problem is null && e.Parent?.Element(W + "rPr")?.Element(W + "rPrChange") is not null)
                    problem = "the run carries a tracked formatting change";
                string chars = name == "t" ? e.Value : name == "tab" ? "\t" : WordMarkup.BreakText(e);
                if (problem is null && chars is [WordMarkup.PageBreak or WordMarkup.ColumnBreak])
                    problem = "a page or column break lies in the match";
                model.Tokens.Add(new(e, null));
                for (int i = 0; i < chars.Length; i++)
                    model.Atoms.Add(new(e, i, model.Tokens.Count - 1, context, problem));
                text.Append(chars);
                continue;
            }
            if (inRun)
            {
                if (!InertRunChildren.Contains(name) && !RunContent.Contains(name))
                    model.Tokens.Add(new(e, name switch
                    {
                        "fldChar" or "instrText" => "a field boundary",
                        "footnoteReference" or "endnoteReference" => "a note reference",
                        "commentReference" => "a comment reference",
                        "drawing" or "pict" or "object" => "a drawing or object",
                        _ => "inline " + name,
                    }));
                continue;
            }
            if (WordMarkup.Range(e) is { } marker)
            {
                bool goBack = marker.Kind == "bookmark" && paragraph.Descendants(W + "bookmarkStart")
                    .Any(b => (string?)b.Attribute(W + "name") == WordMarkup.GoBack && (string?)b.Attribute(W + "id") == (string?)e.Attribute(W + "id"));
                if (!goBack)
                    model.Tokens.Add(new(e, "a " + marker.Kind + " boundary"));
            }
            else if (name is "del" or "moveFrom")
                model.Tokens.Add(new(e, "a tracked deletion"));
            else if (name switch
            {
                "fldSimple" => "a field boundary",
                "sdt" => "a content control boundary",
                "smartTag" or "customXml" => "a smart-tag or custom XML boundary",
                "subDoc" => "a subdocument",
                _ => null,
            } is { } boundary)
                model.Tokens.Add(new(e, boundary));
        }
        model.Text = text.ToString();
        return model;
    }

    // Deleted text and duplicate fallback content are not part of the extracted text.
    static bool Skipped(XElement e, XElement paragraph)
    {
        for (var a = e.Parent; a is not null && a != paragraph; a = a.Parent)
            if (a.Name == W + "del" || a.Name == W + "moveFrom" || a.Name == W + "pPr" || a.Name == WordMarkup.Mc + "Fallback")
                return true;
        return e.Name == W + "pPr";
    }

    // The run container (null = the paragraph itself, or a hyperlink) and why it is unsafe.
    static (XElement? Context, string? Problem) Container(XElement e, XElement paragraph)
    {
        if (e.Parent?.Name != W + "r")
            return (null, "text outside a run");
        XElement? context = null;
        for (var a = e.Parent.Parent; a is not null && a != paragraph; a = a.Parent)
        {
            string? problem = a.Name.LocalName switch
            {
                _ when a.Name.Namespace != W => "inside a drawing or text box",
                "hyperlink" when context is null => null,
                "ins" or "moveTo" or "moveFrom" => "inside a tracked revision",
                "fldSimple" => "inside a field; updating the field would discard the change",
                "sdt" or "sdtContent" => "inside a content control",
                "smartTag" or "customXml" => "inside smart-tag or custom XML markup",
                "txbxContent" or "drawing" or "pict" => "inside a drawing or text box",
                _ => "inside " + a.Name.LocalName + " markup",
            };
            if (problem is not null)
                return (null, problem);
            context = a;
        }
        return (context, null);
    }

    /// <summary>Finds matches in each paragraph and classifies them.</summary>
    internal static List<Match> Find(IEnumerable<Paragraph> paragraphs, Func<string, IEnumerable<(int Offset, int Length)>> finder, int limit)
    {
        var result = new List<Match>();
        var fields = new Dictionary<XElement, HashSet<XElement>>();
        foreach (var paragraph in paragraphs)
        {
            if (!fields.TryGetValue(paragraph.Story, out var fieldText))
                fields[paragraph.Story] = fieldText = FieldText(paragraph.Story);
            var model = Build(paragraph.Element, fieldText);
            model.ParagraphProblem = paragraph.Problem ?? model.ParagraphProblem;
            foreach (var (offset, length) in finder(model.Text))
            {
                if (result.Count >= limit)
                    throw new FoliraException("too_many_matches", $"More than {limit} matches; nothing was replaced.", "Narrow the text, scope or locator range.");
                result.Add(new(paragraph, offset, length, model.Text.Substring(offset, length), Problem(model, offset, length)));
            }
        }
        return result;
    }

    static string? Problem(Model model, int offset, int length)
    {
        if (model.ParagraphProblem is not null)
            return model.ParagraphProblem;
        var atoms = model.Atoms.GetRange(offset, length);
        if (atoms.FirstOrDefault(a => a.Problem is not null) is { } unsafeAtom)
            return unsafeAtom.Problem;
        if (atoms.Any(a => a.Context != atoms[0].Context))
            return "the match crosses a hyperlink boundary";
        for (int t = atoms[0].Token; t <= atoms[^1].Token; t++)
            if (model.Tokens[t].Barrier is { } barrier)
                return "the match crosses " + barrier;
        return null;
    }

    /// <summary>
    /// Splices safe matches with their replacement text (\n = line break, \t = tab).
    /// Matches of one paragraph are applied from right to left so earlier offsets stay valid.
    /// </summary>
    internal static void Apply(IEnumerable<(Match Match, string Replacement)> replacements)
    {
        foreach (var group in replacements.GroupBy(r => r.Match.Paragraph.Element))
        {
            var paragraph = group.Key;
            var model = Build(paragraph, FieldText(group.First().Match.Paragraph.Story));
            var touched = new HashSet<XElement>();
            foreach (var (match, replacement) in group.OrderByDescending(r => r.Match.Offset))
            {
                if (match.Problem is not null)
                    throw new InvalidOperationException("Unsafe match passed to Apply");
                Splice(model.Atoms.GetRange(match.Offset, match.Length), replacement, touched);
            }
            // Emptied text first, so a run left with nothing but properties is removed too.
            foreach (var t in paragraph.Descendants(W + "t").Where(t => t.Value.Length == 0 && touched.Contains(t.Parent!)).ToList())
                t.Remove();
            foreach (var run in touched.Where(r => r.Parent is not null && !r.Elements().Any(e => e.Name != W + "rPr")).ToList())
                run.Remove();
        }
    }

    static void Splice(List<Atom> atoms, string replacement, HashSet<XElement> touched)
    {
        var first = atoms[0];
        var last = atoms[^1];
        var nodes = Nodes(replacement);
        var covered = atoms.Select(a => a.Element).Distinct().ToList();
        foreach (var element in covered)
            touched.Add(element.Parent!);
        string suffix = "";
        if (last.Element.Name == W + "t")
            suffix = last.Element.Value[(last.Offset + 1)..];
        if (first.Element.Name == W + "t")
        {
            // The first text element keeps its prefix, so earlier matches stay addressable.
            string prefix = first.Element.Value[..first.Offset];
            SetText(first.Element, prefix);
            if (first.Element == last.Element && suffix.Length > 0)
                nodes.Add(Text(suffix));
            first.Element.AddAfterSelf(nodes);
            covered.Remove(first.Element);
        }
        else
            first.Element.AddBeforeSelf(nodes);
        foreach (var element in covered)
        {
            if (element == last.Element && element.Name == W + "t" && suffix.Length > 0)
                SetText(element, suffix);
            else
                element.Remove();
        }
    }

    static List<XElement> Nodes(string text)
    {
        var nodes = new List<XElement>();
        var lines = text.Split('\n');
        for (int line = 0; line < lines.Length; line++)
        {
            if (line > 0)
                nodes.Add(new XElement(W + "br"));
            var segments = lines[line].Split('\t');
            for (int s = 0; s < segments.Length; s++)
            {
                if (s > 0)
                    nodes.Add(new XElement(W + "tab"));
                if (segments[s].Length > 0)
                    nodes.Add(Text(segments[s]));
            }
        }
        return nodes;
    }

    static XElement Text(string value) => new(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value);

    static void SetText(XElement t, string value)
    {
        t.Value = value;
        t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
    }

    /// <summary>Extracted text length of a paragraph after splicing (bounded like read_word).</summary>
    internal static int TextLength(XElement paragraph, XElement story) => Build(paragraph, FieldText(story)).Text.Length;
}
