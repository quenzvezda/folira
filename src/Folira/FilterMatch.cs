using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Folira;

// The match of a column filter: the text modes of keyMatch, and comparisons of numbers and dates.
public sealed class FilterModesAttribute() : AllowedValuesAttribute("exact", "trimmed", "caseInsensitive", "trimmedCaseInsensitive", "contains", "containsCaseInsensitive",
    "notEquals", "gt", "gte", "lt", "lte", "blank", "notBlank");

// Column filters of find_rows and summarize. A comparison takes a number (1500.5) or an ISO date
// or date-time as its value and looks at cells of that kind only; text cells count when they hold
// exactly such a number or ISO date, as in CSV files. A date without a time compares whole days.
internal static class FilterMatch
{
    internal static readonly string[] Modes = AllowedValueSets.Values(new FilterModesAttribute());
    static readonly Regex PlainNumber = new(@"^[+-]?[0-9]+(\.[0-9]+)?$", RegexOptions.CultureInvariant);
    static readonly Regex IsoDate = new(@"^[0-9]{4}-(0[1-9]|1[0-2])-(0[1-9]|[12][0-9]|3[01])(T[0-9]{2}:[0-9]{2}(:[0-9]{2}(\.[0-9]{1,7})?)?)?$", RegexOptions.CultureInvariant);

    internal static bool IsBlank(StoredCell? cell) => cell is null || cell.Image is null && cell.Interpretation is null && string.IsNullOrWhiteSpace(cell.Value);

    // The number a cell holds; null for dates, times and other text.
    internal static decimal? Number(StoredCell cell)
        => cell.Interpretation is null && cell.Value is { } value && (cell.ValueType == "number" || cell.ValueType == "string" && PlainNumber.IsMatch(value.Trim()))
            && decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal number) ? number : null;

    // The ISO date or date-time a cell holds. text: whether ISO text counts, as in CSV files.
    internal static string? Date(StoredCell cell, bool text = true)
    {
        if (cell.Interpretation is not null) return cell.InterpretationStatus?.StartsWith("date_serial_", StringComparison.Ordinal) == true ? cell.Interpretation : null;
        return cell.ValueType is "iso-date" || text && cell.ValueType == "string" ? cell.Value is { } value && IsoDate.IsMatch(value.Trim()) ? value.Trim() : null : null;
    }

    internal static void Validate(ColumnFilter filter)
    {
        TextMatch.Validate(filter.Match, Modes, "filter match");
        if (filter.Match is "blank" or "notBlank")
        {
            if (filter.Value.Length > 0) throw new InputException($"A filter with match {filter.Match} takes no value.");
        }
        else if (filter.Match is "gt" or "gte" or "lt" or "lte")
        {
            if (!PlainNumber.IsMatch(filter.Value) && !IsoDate.IsMatch(filter.Value))
                throw new InputException($"A filter with match {filter.Match} needs a number such as 1500.5 or an ISO date such as 2026-12-31, not \"{(filter.Value.Length > 40 ? filter.Value[..40] + "..." : filter.Value)}\".");
        }
        else if (filter.Match != "notEquals") TextMatch.RequireUsableExpected(filter.Value, filter.Match, "filter value");
    }

    internal static Func<StoredCell?, bool> Compile(ColumnFilter filter)
    {
        if (filter?.Value is null || filter.Value.Length > 64000) throw new InputException("Each filter needs a header, and a value of at most 64000 characters unless match is blank or notBlank.");
        Validate(filter);
        string expected = filter.Value, mode = filter.Match;
        switch (mode)
        {
            case "blank": return IsBlank;
            case "notBlank": return cell => !IsBlank(cell);
            // Numbers are equal by value (1 and 1.0); a blank cell differs from every value.
            case "notEquals":
                decimal? unwanted = PlainNumber.IsMatch(expected) ? decimal.Parse(expected, CultureInfo.InvariantCulture) : null;
                return cell => !(cell is not null && (cell.Value == expected || cell.Interpretation == expected || unwanted is not null && cell.ValueType == "number" && Number(cell) == unwanted));
            case "gt" or "gte" or "lt" or "lte":
                bool Holds(int order) => mode switch { "gt" => order > 0, "gte" => order >= 0, "lt" => order < 0, _ => order <= 0 };
                if (PlainNumber.IsMatch(expected))
                {
                    decimal limit = decimal.Parse(expected, CultureInfo.InvariantCulture);
                    return cell => cell is not null && Number(cell) is { } number && Holds(number.CompareTo(limit));
                }
                return cell => cell is not null && Date(cell) is { } date && Holds(expected.Length == 10
                    ? string.CompareOrdinal(date[..10], expected) : string.CompareOrdinal(date.Length == 10 ? date + "T00:00:00" : date, expected));
            default: return cell => TextMatch.Matches(cell?.Value, expected, mode);
        }
    }
}
