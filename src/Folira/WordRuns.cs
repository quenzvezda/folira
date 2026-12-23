using System.Text;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Opt-in inline run extraction for read (body and other parts). Adjacent runs with the
// same reported formatting are merged, and default-valued properties are omitted, so
// the list stays close to the plain text size. Only direct run properties are
// reported; formatting inherited from paragraph/character styles is not resolved.
// strike and highlight carry meaning (withdrawn text, colour legends), so they are reported
// with their value although edit_word cannot write them.
// Direct properties the writer cannot reproduce (colour, size, font, rStyle, ...) are
// named in a read-only otherFormatting list so a read/replace round trip never drops
// them silently; edit_word ignores that field.
public sealed partial class WordReader
{
    internal const int MaxRunsPerParagraph = 4000;

    List<Dictionary<string, object>> Runs(XElement paragraph)
    {
        var runs = new List<Dictionary<string, object>>();
        foreach (var run in paragraph.Descendants(W + "r"))
        {
            if (run.Ancestors(W + "del").Any() || run.Ancestors(W + "moveFrom").Any() || run.Ancestors(WordMarkup.Mc + "Fallback").Any())
                continue;
            string text = RunText(run);
            if (text.Length == 0)
                continue;
            var properties = run.Element(W + "rPr");
            var item = new Dictionary<string, object> { ["text"] = text };
            if (On(properties?.Element(W + "b")))
                item["bold"] = true;
            if (On(properties?.Element(W + "i")))
                item["italic"] = true;
            if (properties?.Element(W + "u") is { } underline && (string?)underline.Attribute(W + "val") != "none")
                item["underline"] = true;
            if (On(properties?.Element(W + "strike")) || On(properties?.Element(W + "dstrike")))
                item["strike"] = true;
            if ((string?)properties?.Element(W + "highlight")?.Attribute(W + "val") is { } colour && colour != "none")
                item["highlight"] = colour;
            var link = run.Ancestors(W + "hyperlink").FirstOrDefault(h => h.Ancestors().Contains(paragraph));
            if (link is not null)
                Hyperlink(link, item);
            if (OtherFormatting(properties, link is not null) is { Length: > 0 } other)
                item["otherFormatting"] = other;
            if (runs.Count > 0 && SameFormatting(runs[^1], item))
                runs[^1]["text"] = (string)runs[^1]["text"] + text;
            else
                runs.Add(item);
            if (runs.Count > MaxRunsPerParagraph)
                throw Unsupported("One paragraph has more than 4000 differently formatted runs.");
        }
        return runs;
    }

    static bool Marked(XElement paragraph) => paragraph.Descendants().Any(e => e.Name == W + "strike" || e.Name == W + "dstrike" || e.Name == W + "highlight");

    // Neighbouring runs of one mark are one text, whatever their other formatting.
    static IEnumerable<string> MarkedTexts(List<Dictionary<string, object>> runs, Func<Dictionary<string, object>, bool> marked)
    {
        var text = new StringBuilder();
        foreach (var run in runs.Append([]))
        {
            if (run.Count > 0 && marked(run)) { text.Append((string)run["text"]); continue; }
            if (text.ToString().Trim() is { Length: > 0 } whole) yield return whole.Length > 200 ? whole[..200] + "..." : whole;
            text.Clear();
        }
    }

    string[] Struck(XElement paragraph) => Marked(paragraph) ? MarkedTexts(Runs(paragraph), r => r.ContainsKey("strike")).Take(20).ToArray() : [];

    // Marks of the body that change what its text means, for the first look at a document: struck
    // texts with their locators, and how many texts each highlight colour has.
    void AddMarks(Dictionary<string, object?> summary, CancellationToken ct)
    {
        const int Listed = 20;
        var struck = new List<object>();
        int count = 0;
        var highlights = new SortedDictionary<string, int>(StringComparer.Ordinal);
        foreach (var (locator, node) in Walk(BodyElements(), BodyPrefix))
        {
            ct.ThrowIfCancellationRequested();
            if (node.Name != W + "p" || !Marked(node)) continue;
            var runs = Runs(node);
            foreach (string text in MarkedTexts(runs, r => r.ContainsKey("strike")))
                if (count++ < Listed) struck.Add(new { locator, text });
            foreach (string colour in runs.Select(r => r.GetValueOrDefault("highlight") as string).OfType<string>().Distinct())
                highlights[colour] = highlights.GetValueOrDefault(colour) + MarkedTexts(runs, r => r.GetValueOrDefault("highlight") as string == colour).Count();
        }
        if (count > 0) summary["struckText"] = struck;
        if (count > Listed) summary["struckTextCount"] = count;
        if (highlights.Count > 0) summary["highlights"] = highlights;
    }

    static string RunText(XElement run)
    {
        var text = new StringBuilder();
        foreach (var child in run.Elements())
        {
            if (child.Name == W + "t")
                text.Append(child.Value);
            else if (child.Name == W + "tab")
                text.Append('\t');
            else if (child.Name == W + "br" || child.Name == W + "cr")
                text.Append(WordMarkup.BreakText(child));
        }
        return text.ToString();
    }

    static bool On(XElement? toggle)
        => toggle is not null && (string?)toggle.Attribute(W + "val") is not ("0" or "false" or "off");

    void Hyperlink(XElement link, Dictionary<string, object> item)
    {
        string? id = (string?)link.Attribute(R + "id");
        var rel = id is null ? null : partRels.SingleOrDefault(r => (string?)r.Attribute("Id") == id);
        if (rel is not null && (string?)rel.Attribute("TargetMode") == "External"
            && ((string?)rel.Attribute("Type"))?.EndsWith("/hyperlink", StringComparison.Ordinal) == true)
            item["hyperlink"] = (string?)rel.Attribute("Target") ?? "";
        else if ((string?)link.Attribute(W + "anchor") is { } anchor)
            item["unsupportedHyperlink"] = "internal bookmark anchor '" + anchor + "'; not writable by edit_word";
        else
            item["unsupportedHyperlink"] = "missing or non-external hyperlink relationship; not writable by edit_word";
    }

    // Run properties that need no otherFormatting marker: b/i/u are reported as flags;
    // lang and noProof only steer proofing; bCs/iCs/szCs are the complex-script twins
    // of b/i/sz (b/i are reported, a set sz is flagged itself, a lone szCs is treated
    // as noise); rPrChange is a tracked-revision record, reported and refused elsewhere.
    static readonly HashSet<string> RepresentedOrSilent = ["b", "i", "u", "lang", "noProof", "bCs", "iCs", "szCs", "rPrChange"];

    // Direct run properties edit_word cannot reproduce, as sorted distinct local names.
    // A non-single underline style is flagged as "u" because the writer only writes
    // single underlines. On hyperlink runs the exact colour Folira writes for links is
    // not flagged, so a Folira-written hyperlink round-trips clean.
    static string[] OtherFormatting(XElement? properties, bool hyperlink)
    {
        if (properties is null)
            return [];
        var names = new SortedSet<string>(StringComparer.Ordinal);
        foreach (var child in properties.Elements())
        {
            string name = child.Name.LocalName;
            if (name == "u")
            {
                if ((string?)child.Attribute(W + "val") is not (null or "single" or "none") || child.Attributes().Any(a => a.Name != W + "val"))
                    names.Add(name);
            }
            else if (hyperlink && name == "color" && child.Attributes().Count() == 1
                && string.Equals((string?)child.Attribute(W + "val"), PackageWriter.HyperlinkColor, StringComparison.OrdinalIgnoreCase))
                continue;
            else if (!RepresentedOrSilent.Contains(name))
                names.Add(name);
        }
        return [.. names];
    }

    static bool SameFormatting(Dictionary<string, object> a, Dictionary<string, object> b)
        => a.Count == b.Count && a.All(pair => pair.Key == "text" || b.TryGetValue(pair.Key, out var value) && SameValue(value, pair.Value));

    static bool SameValue(object a, object b)
        => a is string[] left && b is string[] right ? left.SequenceEqual(right, StringComparer.Ordinal) : Equals(a, b);
}
