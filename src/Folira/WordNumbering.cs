using System.Globalization;
using System.Text;
using System.Text.Json.Serialization;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

/// <summary>
/// The numbering of a paragraph as Word shows it: the evaluated label (omitted for bullets and
/// for a level that shows none), the 1-based level and the stored number format.
/// </summary>
public sealed record WordListItem(
    [property: JsonPropertyName("label"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Label,
    [property: JsonPropertyName("level")] int Level,
    [property: JsonPropertyName("format")] string Format);

// List and heading numbers, counted from numbering.xml without Office. The counting rules that
// the format leaves open follow the labels Word itself reports (Range.ListFormat.ListString):
// - Counters belong to the abstract numbering definition, so instances of it continue each other.
// - A startOverride restarts only the level of the first paragraph that uses its instance.
// - A level that a deeper item skipped counts as used: 1.1 is followed by 2.
// - A paragraph whose mark is deleted, moved away or hidden is not counted; an empty one is.
// - A label naming a deeper level is empty, and a bullet or unnumbered level adds no digits to it.
public sealed partial class WordReader
{
    sealed record NumberLevel(string Format, string Text, int Start, int? Restart, bool Legal, string? Style);
    sealed record NumberInstance(string Definition, Dictionary<int, NumberLevel> Levels, HashSet<int> Restarts);

    // Paragraph styles: whether the style has numPr, and its numId and ilvl. Filled by LoadStyles.
    readonly Dictionary<string, (bool Numbered, string? NumId, int? Level)> styleNumbering = new(StringComparer.Ordinal);
    // Numbering styles (abstractNum/numStyleLink) to their numId.
    readonly Dictionary<string, string> numberingStyles = new(StringComparer.Ordinal);
    Dictionary<string, NumberInstance>? numberInstances;
    readonly Dictionary<XDocument, Dictionary<XElement, WordListItem>> listItems = [];

    void LoadStyleNumbering(XElement style, string type, string id)
    {
        var numPr = style.Element(W + "pPr")?.Element(W + "numPr");
        string? numId = (string?)numPr?.Element(W + "numId")?.Attribute(W + "val");
        if (type == "paragraph")
            styleNumbering[id] = (numPr is not null, numId, (int?)numPr?.Element(W + "ilvl")?.Attribute(W + "val"));
        else if (type == "numbering" && numId is not null)
            numberingStyles[id] = numId;
    }

    /// <summary>
    /// The list item a paragraph shows, or null. Each part (body, a header, all comments, ...) is
    /// counted once in document order, on first use.
    /// </summary>
    WordListItem? ListItem(XElement paragraph)
    {
        if (paragraph.Document is not { } part)
            return null;
        if (!listItems.TryGetValue(part, out var items))
            listItems[part] = items = CountListItems(part);
        return items.GetValueOrDefault(paragraph);
    }

    Dictionary<XElement, WordListItem> CountListItems(XDocument part)
    {
        var items = new Dictionary<XElement, WordListItem>();
        numberInstances ??= LoadNumbering();
        if (numberInstances.Count == 0)
            return items;
        var counters = new Dictionary<string, int?[]>(StringComparer.Ordinal);
        var used = new HashSet<string>(StringComparer.Ordinal);
        foreach (var paragraph in part.Descendants(W + "p"))
        {
            if (NumberingOf(paragraph) is not { } found || !numberInstances.TryGetValue(found.NumId, out var instance) || MarkGone(paragraph)
                || paragraph.Ancestors().Any(a => a.Name == W + "txbxContent" || a.Name == WordMarkup.Mc + "Fallback"))
                continue;
            int level = found.Level;
            var definition = instance.Levels.GetValueOrDefault(level);
            // Word shows no number when a style's numbering points at a level linked to another style.
            if (found.Style is not null && definition?.Style is { } linked && linked != found.Style)
                continue;
            if (!counters.TryGetValue(instance.Definition, out var counter))
                counters[instance.Definition] = counter = new int?[9];
            if (used.Add(found.NumId) && instance.Restarts.Contains(level))
                counter[level] = null;
            for (int upper = 0; upper < level; upper++)
                counter[upper] ??= instance.Levels.GetValueOrDefault(upper)?.Start ?? 1;
            counter[level] = counter[level] is { } count ? unchecked(count + 1) : definition?.Start ?? 1;
            for (int deeper = level + 1; deeper < counter.Length; deeper++)
                if (level < Math.Min(deeper, instance.Levels.GetValueOrDefault(deeper)?.Restart ?? deeper))
                    counter[deeper] = null;
            string format = definition?.Format ?? "none";
            string? label = definition is null || format == "bullet" ? null : Label(instance, definition, level, counter);
            items[paragraph] = new(label.NullIfBlank(), level + 1, format);
        }
        return items;
    }

    // Direct numbering properties, else those of the paragraph style chain. Style is the nearest
    // style with numbering when the level comes from styles.
    (string NumId, int Level, string? Style)? NumberingOf(XElement paragraph)
    {
        var pPr = paragraph.Element(W + "pPr");
        var numPr = pPr?.Element(W + "numPr");
        string? numId = (string?)numPr?.Element(W + "numId")?.Attribute(W + "val");
        int? level = (int?)numPr?.Element(W + "ilvl")?.Attribute(W + "val");
        string? owner = null;
        if (numId is null)
        {
            bool direct = level is not null;
            string? style = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val") ?? defaultParagraphStyle;
            for (int depth = 0; style is not null && depth < MaxStyleDepth && styleNumbering.TryGetValue(style, out var entry); depth++)
            {
                if (entry.Numbered && !direct) owner ??= style;
                level ??= entry.Level;
                if (entry.NumId is not null) { numId = entry.NumId; break; }
                style = paragraphStyles.TryGetValue(style, out var chain) ? chain.BasedOn : null;
            }
        }
        return numId is null or "0" ? null : (numId, Math.Clamp(level ?? 0, 0, 8), owner);
    }

    static bool MarkGone(XElement paragraph)
        => paragraph.Element(W + "pPr")?.Element(W + "rPr") is { } mark
            && (mark.Element(W + "del") is not null || mark.Element(W + "moveFrom") is not null || On(mark.Element(W + "vanish")));

    static string Label(NumberInstance instance, NumberLevel definition, int level, int?[] counter)
    {
        var label = new StringBuilder();
        string text = definition.Text;
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] != '%' || i + 1 >= text.Length || text[i + 1] is < '1' or > '9')
            {
                label.Append(text[i]);
                continue;
            }
            int named = text[++i] - '1';
            if (named > level)
                return "";
            string format = instance.Levels.GetValueOrDefault(named)?.Format ?? "none";
            if (format is not ("bullet" or "none"))
                label.Append(FormatNumber(counter[named] ?? 1, definition.Legal ? "decimal" : format));
        }
        return label.ToString().Trim();
    }

    // Formats outside this list (number words, East Asian and other scripts) show decimal digits;
    // the item's format names the stored one.
    static string FormatNumber(int value, string format)
    {
        string digits = value.ToString(CultureInfo.InvariantCulture);
        switch (format)
        {
            case "decimalZero":
                return value is >= 0 and < 10 ? "0" + digits : digits;
            case "lowerLetter" or "upperLetter" when value is >= 1 and <= 780:
                return new string((char)((format == "lowerLetter" ? 'a' : 'A') + (value - 1) % 26), (value - 1) / 26 + 1);
            case "lowerRoman" or "upperRoman" when value is >= 1 and <= 32767:
                string roman = Roman(value);
                return format == "lowerRoman" ? roman.ToLowerInvariant() : roman;
            case "ordinal":
                return digits + ((value % 100) is 11 or 12 or 13 ? "th" : (value % 10) switch { 1 => "st", 2 => "nd", 3 => "rd", _ => "th" });
            default:
                return digits;
        }
    }

    static string Roman(int value)
    {
        var roman = new StringBuilder();
        foreach (var (amount, symbol) in new[] { (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") })
            for (; value >= amount; value -= amount)
                roman.Append(symbol);
        return roman.ToString();
    }

    Dictionary<string, NumberInstance> LoadNumbering()
    {
        var instances = new Dictionary<string, NumberInstance>(StringComparer.Ordinal);
        var rel = rels.FirstOrDefault(r => ((string?)r.Attribute("Type"))?.EndsWith("/numbering", StringComparison.Ordinal) == true && (string?)r.Attribute("TargetMode") != "External");
        if (rel is null || Resolve("word/document.xml", rel) is not { } part || zip.GetEntry(part) is null || Load(zip, part).Root is not { } numbering)
            return instances;
        var definitions = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var definition in numbering.Elements(W + "abstractNum"))
            if ((string?)definition.Attribute(W + "abstractNumId") is { } id)
                definitions[id] = definition;
        var nums = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var num in numbering.Elements(W + "num"))
            if ((string?)num.Attribute(W + "numId") is { } id)
                nums[id] = num;
        var parsed = new Dictionary<string, Dictionary<int, NumberLevel>>(StringComparer.Ordinal);
        foreach (var (numId, num) in nums)
        {
            string definition = (string?)num.Element(W + "abstractNumId")?.Attribute(W + "val") ?? "";
            if (!parsed.TryGetValue(definition, out var shared))
                parsed[definition] = shared = Levels(definition, definitions, nums);
            var levels = new Dictionary<int, NumberLevel>(shared);
            var restarts = new HashSet<int>();
            foreach (var over in num.Elements(W + "lvlOverride"))
            {
                if ((int?)over.Attribute(W + "ilvl") is not (>= 0 and <= 8 and int level))
                    continue;
                if (over.Element(W + "lvl") is { } replaced)
                    levels[level] = Level(replaced);
                if ((int?)over.Element(W + "startOverride")?.Attribute(W + "val") is not { } start)
                    continue;
                restarts.Add(level);
                if (levels.TryGetValue(level, out var current))
                    levels[level] = current with { Start = start };
            }
            instances[numId] = new(definition, levels, restarts);
        }
        return instances;
    }

    // A definition with numStyleLink takes its levels from the definition its numbering style uses.
    Dictionary<int, NumberLevel> Levels(string definition, Dictionary<string, XElement> definitions, Dictionary<string, XElement> nums)
    {
        var levels = new Dictionary<int, NumberLevel>();
        for (int depth = 0; depth < MaxStyleDepth && definitions.TryGetValue(definition, out var element); depth++)
        {
            foreach (var lvl in element.Elements(W + "lvl"))
                if ((int?)lvl.Attribute(W + "ilvl") is >= 0 and <= 8 and int level)
                    levels[level] = Level(lvl);
            if (levels.Count > 0 || (string?)element.Element(W + "numStyleLink")?.Attribute(W + "val") is not { } link
                || !numberingStyles.TryGetValue(link, out var numId) || !nums.TryGetValue(numId, out var num))
                break;
            definition = (string?)num.Element(W + "abstractNumId")?.Attribute(W + "val") ?? "";
        }
        return levels;
    }

    static NumberLevel Level(XElement lvl)
    {
        // A custom format is stored in mc:AlternateContent with a plain one in mc:Fallback.
        var format = lvl.Element(W + "numFmt") ?? lvl.Descendants(WordMarkup.Mc + "Fallback").Elements(W + "numFmt").FirstOrDefault();
        return new(
            (string?)format?.Attribute(W + "val") ?? "decimal",
            (string?)lvl.Element(W + "lvlText")?.Attribute(W + "val") ?? "",
            (int?)lvl.Element(W + "start")?.Attribute(W + "val") ?? 0,
            (int?)lvl.Element(W + "lvlRestart")?.Attribute(W + "val"),
            On(lvl.Element(W + "isLgl")),
            (string?)lvl.Element(W + "pStyle")?.Attribute(W + "val"));
    }
}
