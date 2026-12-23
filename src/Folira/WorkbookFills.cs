using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Fill colours and hidden rows, which often carry meaning no value repeats: yellow rows are the
// team's priorities, rows a filter hides are closed. A fill is the colour stored in the cell's
// own format, as six hex digits without '#', the notation create_workbook and edit_workbook
// use; colours a table style or conditional formatting adds when Excel draws the sheet are not
// known here. The file does not tell a row hidden by a filter from one hidden by hand.
public sealed partial class WorkbookReader
{
    const string White = "FFFFFF";

    // Fill colour by cell format index (cellXfs); null = no fill.
    readonly List<string?> fillColors = [];
    // Hidden rows seen so far, by sheet: a row is recorded before Rows yields it.
    readonly Dictionary<string, HashSet<int>> hiddenRows = new(StringComparer.Ordinal);

    bool IsHidden(string sheet, int row) => hiddenRows.TryGetValue(sheet, out var rows) && rows.Contains(row);

    void NoteHidden(string sheet, int row)
    {
        if (!hiddenRows.TryGetValue(sheet, out var rows)) hiddenRows[sheet] = rows = [];
        rows.Add(row);
    }

    void LoadFills(XElement styles, List<XElement> workbookRelationships)
    {
        string?[]? theme = null;
        string[] palette = styles.Element(S + "colors")?.Element(S + "indexedColors")?.Elements(S + "rgbColor").Select(c => Rgb((string?)c.Attribute("rgb")) ?? "000000").ToArray() is { Length: > 0 } custom ? custom : IndexedColors;
        // Indexes 64 and 65 are the automatic colours, which a fill shows as white.
        string? Colour(XElement? color)
        {
            if (color is null) return null;
            string? rgb;
            if (color.Attribute("rgb") is { } stored) rgb = Rgb(stored.Value);
            else if (Index(color, "indexed") is { } index) rgb = index is 64 or 65 ? White : palette.ElementAtOrDefault(index) ?? IndexedColors.ElementAtOrDefault(index);
            else if (Index(color, "theme") is { } number) rgb = (theme ??= ThemeColors(workbookRelationships)).ElementAtOrDefault(number);
            else return null;
            return rgb is null ? "unknown" : Tinted(rgb, double.TryParse((string?)color.Attribute("tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out double tint) ? tint : 0);
        }
        // A pattern other than solid (dots, stripes) shows its background colour between the marks.
        var fills = (styles.Element(S + "fills")?.Elements(S + "fill") ?? []).Select(fill =>
        {
            if (fill.Element(S + "gradientFill") is not null) return "gradient";
            var pattern = fill.Element(S + "patternFill");
            return (string?)pattern?.Attribute("patternType") switch
            {
                null or "none" => null,
                "solid" => Colour(pattern!.Element(S + "fgColor")),
                _ => Colour(pattern!.Element(S + "bgColor")),
            };
        }).ToArray();
        foreach (var xf in styles.Element(S + "cellXfs")?.Elements(S + "xf") ?? [])
            fillColors.Add(fills.ElementAtOrDefault(Index(xf, "fillId") ?? 0));
    }

    static int? Index(XElement element, string attribute)
        => int.TryParse((string?)element.Attribute(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : null;

    // RRGGBB of a stored AARRGGBB (or RRGGBB) colour.
    static string? Rgb(string? value)
        => value is { Length: 6 or 8 } && value.All(char.IsAsciiHexDigit) ? value[^6..].ToUpperInvariant() : null;

    // The theme's colours in the order cell formats number them: the two light/dark pairs are
    // swapped compared with the theme part. A missing or damaged theme leaves them unknown.
    string?[] ThemeColors(List<XElement> workbookRelationships)
    {
        try
        {
            var rel = workbookRelationships.FirstOrDefault(r => ((string?)r.Attribute("Type"))?.EndsWith("/theme", StringComparison.Ordinal) == true);
            if (rel is null || (string?)rel.Attribute("TargetMode") == "External" || Resolve("xl/workbook.xml", rel) is not { } part || zip.GetEntry(part) is null)
                return [];
            var scheme = Load(zip, part).Root?.Element(A + "themeElements")?.Element(A + "clrScheme");
            return new[] { "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" }.Select(name =>
            {
                var color = scheme?.Element(A + name);
                return Rgb((string?)color?.Element(A + "srgbClr")?.Attribute("val") ?? (string?)color?.Element(A + "sysClr")?.Attribute("lastClr"));
            }).ToArray();
        }
        catch (Exception e) when (e is XmlException or InvalidDataException or FoliraException) { return []; }
    }

    // A tint lightens (positive) or darkens (negative) the luminance of the colour. Excel does this
    // in whole numbers on a scale of 240; the same steps give the colour it shows, not a near one.
    static string Tinted(string rgb, double tint)
    {
        if (tint == 0 || !double.IsFinite(tint)) return rgb;
        const int Scale = 240, Third = Scale / 3, Sixth = Scale / 6;
        int r = Convert.ToInt32(rgb[..2], 16), g = Convert.ToInt32(rgb[2..4], 16), b = Convert.ToInt32(rgb[4..], 16);
        int max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b)), sum = max + min, range = max - min;
        int light = (sum * Scale + 255) / 510, hue = 0, saturation = 0;
        if (range > 0)
        {
            saturation = light <= Scale / 2 ? (range * Scale + sum / 2) / sum : (range * Scale + (510 - sum) / 2) / (510 - sum);
            int Distance(int channel) => ((max - channel) * Sixth + range / 2) / range;
            hue = max == r ? Distance(b) - Distance(g) : max == g ? Third + Distance(r) - Distance(b) : 2 * Third + Distance(g) - Distance(r);
        }
        tint = Math.Clamp(tint, -1, 1);
        light = tint < 0 ? (int)(light * (1 + tint)) : (int)(light * (1 - tint)) + Scale - (int)(Scale * (1 - tint));
        int high = light <= Scale / 2 ? (light * (Scale + saturation) + Scale / 2) / Scale : light + saturation - (light * saturation + Scale / 2) / Scale;
        int low = 2 * light - high;
        string Channel(int at)
        {
            at = (at + Scale) % Scale;
            int value = at < Sixth ? low + ((high - low) * at + Sixth / 2) / Sixth
                : at < Scale / 2 ? high
                : at < 2 * Third ? low + ((high - low) * (2 * Third - at) + Sixth / 2) / Sixth
                : low;
            return Math.Clamp((value * 255 + Scale / 2) / Scale, 0, 255).ToString("X2", CultureInfo.InvariantCulture);
        }
        return Channel(hue + Third) + Channel(hue) + Channel(hue - Third);
    }

    static readonly string[] IndexedColors = ("000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF "
        + "800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF "
        + "000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 "
        + "3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333").Split(' ');

    // The colour of a find_rows filter: #RRGGBB, RRGGBB or AARRGGBB.
    static string? FillFilter(string? color)
        => color is null ? null : Rgb(color.Trim().TrimStart('#')) ?? throw new InputException("fillColor must be six hex RGB digits such as FFFF00, as fills in read shows them.");

    // Neighbouring cells of one fill as one entry: {"A:X":"FFFF00"}. White looks like no fill and is left out.
    internal static Dictionary<string, string>? FillRuns(IEnumerable<(int Column, string? Color)> cells)
    {
        Dictionary<string, string>? runs = null;
        int first = 0, last = 0;
        string? color = null;
        void Close() { if (color is not null) (runs ??= new(StringComparer.Ordinal))[first == last ? Column(first) : Column(first) + ":" + Column(last)] = color; }
        foreach (var (column, next) in cells)
        {
            string? shown = next == White ? null : next;
            if (shown == color && column == last + 1) { last = column; continue; }
            Close();
            (first, last, color) = (column, column, shown);
        }
        Close();
        return runs;
    }
}
