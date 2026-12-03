using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Opt-in inline run extraction for read_word/read_word_parts. Adjacent runs with the
// same reported formatting are merged, and default-valued properties are omitted, so
// the list stays close to the plain text size. Only direct run properties are
// reported; formatting inherited from paragraph/character styles is not resolved.
public sealed partial class WordReader
{
    internal const int MaxRunsPerParagraph = 4000;

    object WithRuns(object block, XElement paragraph)
    {
        var node = JsonSerializer.SerializeToNode(block)!.AsObject();
        node["runs"] = JsonSerializer.SerializeToNode(Runs(paragraph));
        return node;
    }

    List<Dictionary<string, object>> Runs(XElement paragraph)
    {
        var runs = new List<Dictionary<string, object>>();
        foreach (var run in paragraph.Descendants(W + "r"))
        {
            if (run.Ancestors(W + "del").Any())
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
            var link = run.Ancestors(W + "hyperlink").FirstOrDefault(h => h.Ancestors().Contains(paragraph));
            if (link is not null)
                Hyperlink(link, item);
            if (runs.Count > 0 && SameFormatting(runs[^1], item))
                runs[^1]["text"] = (string)runs[^1]["text"] + text;
            else
                runs.Add(item);
            if (runs.Count > MaxRunsPerParagraph)
                throw Unsupported("One paragraph has more than 4000 differently formatted runs.");
        }
        return runs;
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
                text.Append('\n');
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

    static bool SameFormatting(Dictionary<string, object> a, Dictionary<string, object> b)
        => a.Count == b.Count && a.All(pair => pair.Key == "text" || b.TryGetValue(pair.Key, out var value) && Equals(value, pair.Value));
}
