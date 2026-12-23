using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Heading detection: direct paragraph outline level first, then the paragraph style
// and its basedOn ancestors. The chain walk is bounded and cycle-safe; a broken chain
// never guesses a heading and is reported on the paragraph instead.
public sealed partial class WordReader
{
    internal const int MaxStyleDepth = 16;
    internal const string StyleCycle = "style:basedOn-cycle";
    internal const string StyleDepth = "style:basedOn-depth";
    readonly Dictionary<string, (int? Outline, string? BasedOn)> paragraphStyles = new(StringComparer.Ordinal);
    string? defaultParagraphStyle;

    void LoadStyles(XDocument styles)
    {
        foreach (var style in styles.Root?.Elements(W + "style") ?? [])
        {
            // basedOn only links styles of the same type; character/table/numbering
            // styles never carry paragraph outline levels.
            string type = (string?)style.Attribute(W + "type") ?? "paragraph";
            string id = (string?)style.Attribute(W + "styleId") ?? "";
            LoadStyleNumbering(style, type, id);
            if (type != "paragraph")
                continue;
            int? outline = (int?)style.Element(W + "pPr")?.Element(W + "outlineLvl")?.Attribute(W + "val");
            string? basedOn = (string?)style.Element(W + "basedOn")?.Attribute(W + "val");
            paragraphStyles[id] = (outline, basedOn);
            if ((string?)style.Attribute(W + "default") is "1" or "true" or "on")
                defaultParagraphStyle = id;
        }
    }

    /// <summary>
    /// Returns the zero-based heading outline level (0..8) or null for body text, plus a
    /// marker when the style chain could not be resolved.
    /// </summary>
    (int? Level, string? Problem) Outline(XElement paragraph)
    {
        var properties = paragraph.Element(W + "pPr");
        int? direct = (int?)properties?.Element(W + "outlineLvl")?.Attribute(W + "val");
        if (direct is not null)
            return (Heading(direct), null);
        string? style = (string?)properties?.Element(W + "pStyle")?.Attribute(W + "val") ?? defaultParagraphStyle;
        var (level, problem) = StyleOutline(style);
        return (Heading(level), problem);
    }

    static int? Heading(int? level) => level is >= 0 and <= 8 ? level : null;

    (int? Level, string? Problem) StyleOutline(string? styleId)
    {
        var visited = new HashSet<string>(StringComparer.Ordinal);
        string? current = styleId;
        while (current is not null)
        {
            if (!visited.Add(current))
                return (null, StyleCycle);
            if (visited.Count > MaxStyleDepth)
                return (null, StyleDepth);
            if (!paragraphStyles.TryGetValue(current, out var style))
                return (null, null);
            // The nearest explicit level wins, including 9 (explicit body text).
            if (style.Outline is not null)
                return (style.Outline, null);
            current = style.BasedOn;
        }
        return (null, null);
    }
}
